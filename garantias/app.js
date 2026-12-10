/* Sanver · Garantías
   Captura y actualización de OT desde el celular o la tablet.
   Cada registro se guarda al instante en una Google Sheet privada (por medio de un Apps Script con clave),
   y la macro del Excel de la matriz los pasa a la tabla MATRIZ. Ningún dato se guarda en GitHub. */
'use strict';

const $ = s => document.querySelector(s);
const $$ = s => [...document.querySelectorAll(s)];
const LS = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} },
  del(k) { try { localStorage.removeItem(k); } catch (e) {} }
};

/* ---------- campos (los nombres son los encabezados de la matriz) ---------- */
const FIELDS = [
  { k: 'folio', h: 'FOLIO DE OT', t: 'num', req: true },
  { k: 'fecha_asig', h: 'FECHA DE ASIGNACION', t: 'date', req: true },
  { k: 'estatus', h: 'ESTATUS DEL EQUIPO', t: 'txt', req: true },
  { k: 'empresa', h: 'EMPRESA', t: 'txt', req: true, chip: true },
  { k: 'responsable', h: 'RESPONSABLE', t: 'txt', req: true },
  { k: 'cliente', h: 'NOMBRE DEL CLIENTE', t: 'txt' },
  { k: 'categoria', h: 'CATEGORIA CLIENTE', t: 'txt', chip: true },
  { k: 'recepcion', h: 'RECEPCION DE EQUIPO', t: 'date' },
  { k: 'fecha_diag', h: 'FECHA DE DIAGNOSTICO', t: 'date' },
  { k: 'fecha_rep', h: 'FECHA DE REPARACION', t: 'date' },
  { k: 'fecha_ent', h: 'FECHA DE ENTREGA', t: 'date' },
  { k: 'tipo', h: 'TIPO DE SERVICIO', t: 'txt', req: true, chip: true },
  { k: 'clave', h: 'CLAVE', t: 'num' },
  { k: 'marca', h: 'MARCA', t: 'txt' },
  { k: 'serie', h: 'NUMERO DE SERIE O ACTIVO', t: 'txt' },
  { k: 'dictamen', h: 'DICTAMEN', t: 'txt' },
  { k: 'procedio', h: 'PROCEDIO A GARANTIA', t: 'txt', chip: true },
  { k: 'costo_ref', h: 'COSTO REFACCION', t: 'num' },
  { k: 'clave_ref', h: 'CLAVE REFACCION O NUM DE PARTE', t: 'txt' },
  { k: 'desc_ref', h: 'DESCRIPCION DE LA REFACCION', t: 'txt' },
  { k: 'tecnico', h: 'TECNICO', t: 'txt' },
  { k: 'observ', h: 'OBSERVACIONES', t: 'txt' },
  { k: 'h_primer', h: 'PRIMER MENSAJE', t: 'time' },
  { k: 'h_resp', h: 'RESPUESTA DE GARANTIAS', t: 'time' },
  { k: 'h_resol', h: 'ASIGNACION DE FOLIO O RESOLUCION VIA REMOTA', t: 'time' }
];
const REQ_NOMBRE = { folio: 'folio', fecha_asig: 'fecha de asignación', estatus: 'estatus', empresa: 'empresa', responsable: 'responsable', tipo: 'tipo de servicio' };

/* ---------- utilidades ---------- */
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
const clean = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
const pad = n => String(n).padStart(2, '0');
const hoyISO = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const ahoraHM = () => { const d = new Date(); return `${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const fechaCorta = iso => /^\d{4}-\d{2}-\d{2}$/.test(iso) ? iso.split('-').reverse().join('/') : iso;
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36) + Math.random().toString(36).slice(2));
let toastT;
function toast(t, err) { const e = $('#toast'); e.textContent = t; e.className = err ? 'e' : ''; e.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => e.hidden = true, err ? 7000 : 3500); }

/* ---------- configuración: llega con el enlace de instalación (#cfg=...) ---------- */
function leerCfgDelEnlace() {
  const m = /[#&?]cfg=([^&#]+)/.exec(location.search + location.hash);
  if (!m) return;
  try {
    const j = JSON.parse(decodeURIComponent(escape(atob(m[1].replace(/-/g, '+').replace(/_/g, '/')))));
    if (j.u && j.k) LS.set('sg_srv', { u: j.u, k: j.k });
  } catch (e) { console.warn('Enlace de configuración inválido', e); }
  history.replaceState(null, '', location.pathname);
}
let SRV = null;

/* ---------- servidor (Apps Script) ---------- */
async function api(metodo, datos) {
  let r;
  try {
    r = metodo === 'GET'
      ? await fetch(SRV.u + '?k=' + encodeURIComponent(SRV.k) + '&t=' + Date.now(), { redirect: 'follow' })
      : await fetch(SRV.u, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ k: SRV.k, quien: LS.get('sg_quien', ''), ...datos }) });
  } catch (e) { const x = new Error('Sin conexión a internet'); x.offline = true; throw x; }
  if (!r.ok) throw new Error('El servidor respondió ' + r.status);
  let j; try { j = await r.json(); } catch (e) { throw new Error('Respuesta inválida del servidor. Revisa que el Apps Script esté implementado para "Cualquier persona".'); }
  if (!j.ok) { const x = new Error(j.error || 'Error del servidor'); x.duplicado = !!j.duplicado; throw x; }
  return j;
}

/* ---------- estado ---------- */
const S = { regs: [], listas: {}, maxFolio: 0, ultimaSync: '' };
let modo = { tipo: 'nuevo' }; // nuevo | editar (registro de la app) | actualizar (OT que solo está en la matriz)

async function cargar() {
  const j = await api('GET');
  const H = j.campos;
  S.regs = j.filas.map(r => { const o = {}; H.forEach((h, i) => o[h] = r[i]); return o; })
    .sort((a, b) => Number(b.ACTUALIZADO) - Number(a.ACTUALIZADO));
  S.listas = j.listas || {};
  S.ultimaSync = j.ultimaSync || '';
  const deApp = S.regs.map(r => Number(r['FOLIO DE OT'])).filter(n => isFinite(n) && n < 9000000);
  S.maxFolio = Math.max(Number(j.maxFolio) || 0, ...deApp, ...cola().map(x => Number(x.datos['FOLIO DE OT']) || 0), 0);
  LS.set('sg_cache', { regs: S.regs, listas: S.listas, maxFolio: S.maxFolio, ultimaSync: S.ultimaSync });
}
function desdeCache() { const c = LS.get('sg_cache', null); if (!c) return false; Object.assign(S, c); return true; }

/* ---------- formulario ---------- */
function pintarListas() {
  const L = S.listas;
  const orden = (k, i) => { // los más usados primero
    const c = {}; S.regs.forEach(r => { const v = norm(r[i]); if (v) c[v] = (c[v] || 0) + 1; });
    if (S.regs.length < 30) return [...(L[k] || [])]; // con pocos registros se respeta el orden de la lista
    return [...(L[k] || [])].sort((a, b) => (c[norm(b)] || 0) - (c[norm(a)] || 0));
  };
  const chips = { tipo: orden('tipo', 'TIPO DE SERVICIO'), empresa: orden('empresa', 'EMPRESA'), categoria: L.categoria || [], procedio: L.procedio || [] };
  Object.entries(chips).forEach(([k, vals]) => {
    $('#c_' + k).innerHTML = vals.map(v => `<button type="button" aria-pressed="false" data-v="${esc(v)}">${esc(v)}</button>`).join('');
  });
  const est = L.estatus || [];
  $('#estatus').innerHTML = '<option value="">Elige…</option>' + [...est.filter(v => /^PENDIENTE/.test(v)), ...est.filter(v => !/^PENDIENTE/.test(v))].map(v => `<option>${esc(v)}</option>`).join('');
  $('#dl_resp').innerHTML = (L.responsable || []).map(v => `<option value="${esc(v)}">`).join('');
  $('#dl_tec').innerHTML = (L.tecnico || []).map(v => `<option value="${esc(v)}">`).join('');
}
const chipVal = k => { const b = $(`#c_${k} button[aria-pressed=true]`); return b ? b.dataset.v : ''; };
function setChip(k, v) {
  const box = $('#c_' + k); const nv = norm(v); let hit = false;
  box.querySelectorAll('button[data-v]').forEach(b => { const on = !!nv && norm(b.dataset.v) === nv; b.setAttribute('aria-pressed', on); hit = hit || on; });
  if (nv && !hit) box.insertAdjacentHTML('beforeend', `<button type="button" aria-pressed="true" data-v="${esc(clean(v))}">${esc(clean(v))}</button>`);
}
function leerForm() {
  const o = {};
  FIELDS.forEach(f => {
    let v = f.chip ? chipVal(f.k) : clean(($('#' + f.k) || {}).value || '');
    if (f.t === 'txt') v = v.toUpperCase();
    if (f.t === 'num') v = v.replace(/[$,\s]/g, '');
    o[f.k] = v;
  });
  return o;
}
function ponerForm(o) {
  FIELDS.forEach(f => {
    const v = o[f.k] == null ? '' : String(o[f.k]);
    if (f.chip) setChip(f.k, v);
    else if (f.k === 'estatus') {
      const sel = $('#estatus');
      if (v && ![...sel.options].some(op => norm(op.value) === norm(v))) sel.insertAdjacentHTML('beforeend', `<option>${esc(v)}</option>`);
      sel.value = ([...sel.options].find(op => norm(op.value) === norm(v)) || { value: '' }).value;
    } else { const el = $('#' + f.k); if (el) el.value = v; }
  });
  $('#secDigital').open = norm(o.tipo) === 'DIGITAL' || !!(o.h_primer || o.h_resp || o.h_resol);
}
const regAForm = r => Object.fromEntries(FIELDS.map(f => [f.k, r[f.h] || '']));
const formADatos = (o, solo) => Object.fromEntries(FIELDS.filter(f => !solo || solo.includes(f.k)).map(f => [f.h, o[f.k] || '']));

function requeridos(activos) { $$('.req').forEach(x => x.hidden = !activos); }
function nuevo() {
  modo = { tipo: 'nuevo' };
  $('#f').reset();
  ponerForm({ folio: S.maxFolio ? String(S.maxFolio + 1) : '', fecha_asig: hoyISO(), recepcion: hoyISO(), estatus: 'PENDIENTE POR LLEGAR', cliente: 'N/A', categoria: 'N/A' });
  $('#folio').readOnly = false; requeridos(true);
  $('#modo').innerHTML = S.maxFolio ? `Nueva OT · folio sugerido: el siguiente al último registrado (${S.maxFolio}). Cámbialo si no corresponde.` : 'Nueva OT · escribe el folio.';
  $('#btnGuardar').textContent = 'Guardar OT';
  pintarPendientes();
}
function editar(reg) {
  const o = regAForm(reg);
  modo = { tipo: 'editar', id: reg.REG_ID, orig: { ...o }, folio: o.folio };
  $('#f').reset(); ponerForm(o); $('#folio').readOnly = true; requeridos(true);
  $('#modo').innerHTML = `Editando la <b>OT ${esc(o.folio)}</b> capturada en la app. Solo se envían los campos que cambies. <button type="button" class="mini" data-nueva>Nueva OT</button>`;
  $('#btnGuardar').textContent = 'Guardar cambios';
  ver('captura'); scrollTo(0, 0);
}
function actualizarDeMatriz(folio) {
  modo = { tipo: 'actualizar', folio };
  $('#f').reset(); ponerForm({ folio }); $('#folio').readOnly = true; requeridos(false);
  $('#modo').innerHTML = `Actualizar la <b>OT ${esc(folio)}</b> que ya está en la matriz. Llena <b>solo lo que cambia</b> (por ejemplo estatus o fecha de entrega); lo vacío no se toca. <button type="button" class="mini" data-nueva>Nueva OT</button>`;
  $('#btnGuardar').textContent = 'Enviar actualización';
  ver('captura'); scrollTo(0, 0);
}
function validar(o) {
  if (!/^\d+$/.test(o.folio)) return 'El folio debe ser un número.';
  if (modo.tipo !== 'actualizar') {
    const faltan = FIELDS.filter(f => f.req && !o[f.k]).map(f => REQ_NOMBRE[f.k]);
    if (faltan.length) return 'Falta: ' + faltan.join(', ');
  }
  if (modo.tipo === 'actualizar' && !FIELDS.some(f => f.k !== 'folio' && o[f.k])) return 'Llena al menos un campo que cambie.';
  for (const k of ['costo_ref', 'clave']) if (o[k] && !isFinite(Number(o[k]))) return 'Revisa ' + (k === 'clave' ? 'la clave' : 'el costo') + ': debe ser número.';
  return '';
}

/* ---------- guardar ---------- */
let guardando = false;
async function guardar() {
  if (guardando) return;
  const o = leerForm(); const e = validar(o);
  if (e) { toast(e, true); return; }
  let peticion;
  if (modo.tipo === 'nuevo') {
    if (S.regs.some(r => r.TIPO_REG === 'ALTA' && r['FOLIO DE OT'] === o.folio)) { toast(`El folio ${o.folio} ya se capturó. Búscalo en "Buscar / editar".`, true); return; }
    peticion = { a: 'alta', id: uid(), datos: formADatos(o) };
  } else if (modo.tipo === 'editar') {
    const cambios = FIELDS.filter(f => f.k !== 'folio' && (o[f.k] || '') !== (modo.orig[f.k] || '')).map(f => f.k);
    if (!cambios.length) { toast('No había cambios que guardar'); return; }
    peticion = { a: 'editar', id: modo.id, datos: formADatos(o, cambios) };
  } else {
    const llenos = FIELDS.filter(f => o[f.k]).map(f => f.k);
    peticion = { a: 'actualizar', id: uid(), datos: formADatos(o, llenos) };
  }
  guardando = true; const b = $('#btnGuardar'); const txt = b.textContent; b.disabled = true; b.innerHTML = '<span class="spin"></span> Guardando…';
  try {
    await api('POST', peticion);
    toast(modo.tipo === 'nuevo' ? `OT ${o.folio} guardada` : modo.tipo === 'editar' ? `OT ${o.folio} actualizada` : `Actualización de la OT ${o.folio} enviada`);
    nuevo(); scrollTo(0, 0); refrescar();
  } catch (err) {
    if (err.offline) { encolar(peticion); toast('Sin señal: quedó guardada en el teléfono y se enviará sola al volver la conexión.', true); nuevo(); scrollTo(0, 0); }
    else toast('No se guardó: ' + err.message, true);
  } finally { guardando = false; b.disabled = false; if (b.querySelector('.spin')) b.textContent = txt; }
}

/* ---------- cola sin señal ---------- */
const cola = () => LS.get('sg_cola', []);
function encolar(p) { const c = cola(); c.push(p); LS.set('sg_cola', c); if (p.a === 'alta') S.maxFolio = Math.max(S.maxFolio, Number(p.datos['FOLIO DE OT']) || 0); pintarPendientes(); }
function pintarPendientes() { const n = cola().length; $('#pendBox').hidden = !n; $('#pendTxt').textContent = n ? `${n} registro${n > 1 ? 's' : ''} guardado${n > 1 ? 's' : ''} en el teléfono, pendiente${n > 1 ? 's' : ''} de enviar.` : ''; }
let enviandoCola = false;
async function enviarCola() {
  if (enviandoCola || !SRV) return; if (!cola().length) return;
  enviandoCola = true; let ok = 0;
  try {
    while (cola().length) {
      const [p, ...resto] = cola();
      try { await api('POST', p); ok++; }
      catch (e) {
        if (e.offline) break;
        toast(`Folio ${p.datos['FOLIO DE OT']}: ${e.message}. Se quitó de pendientes.`, true);
      }
      LS.set('sg_cola', resto);
    }
  } finally { enviandoCola = false; pintarPendientes(); }
  if (ok) { toast(`${ok} registro${ok > 1 ? 's' : ''} pendiente${ok > 1 ? 's' : ''} enviado${ok > 1 ? 's' : ''}`); refrescar(); }
}

/* ---------- buscar ---------- */
let filtro = 'todas';
function pintarLista() {
  const q = norm($('#q').value); const hoy = hoyISO();
  let xs = S.regs;
  if (filtro === 'pend') xs = xs.filter(r => /^PENDIENTE/.test(norm(r['ESTATUS DEL EQUIPO'])));
  if (filtro === 'hoy') xs = xs.filter(r => new Date(Number(r.ACTUALIZADO)).toDateString() === new Date().toDateString() || r['FECHA DE ASIGNACION'] === hoy);
  if (q) xs = xs.filter(r => ['FOLIO DE OT', 'ESTATUS DEL EQUIPO', 'RESPONSABLE', 'NOMBRE DEL CLIENTE', 'TIPO DE SERVICIO', 'CAPTURO'].some(h => norm(r[h]).includes(q)));
  let extra = '';
  if (/^\d+$/.test(q) && !S.regs.some(r => r.TIPO_REG === 'ALTA' && r['FOLIO DE OT'] === q)) {
    extra = `<button class="ot" data-act="${esc(q)}"><div class="r1"><span class="num">OT ${esc(q)}</span><span class="st p">ACTUALIZAR</span></div><div class="d">Si esta OT ya está en la matriz, toca aquí para cambiar su estatus, fechas o dictamen.</div></button>`;
  }
  $('#cuenta').textContent = `${xs.length} registro${xs.length === 1 ? '' : 's'} hecho${xs.length === 1 ? '' : 's'} con la app` + (S.ultimaSync ? ` · el Excel tomó los datos por última vez el ${new Date(S.ultimaSync).toLocaleString('es-MX', { dateStyle: 'medium', timeStyle: 'short' })}` : '');
  $('#lista').innerHTML = extra + (xs.slice(0, 150).map(r => {
    const est = clean(r['ESTATUS DEL EQUIPO']); const cls = /^PENDIENTE/.test(norm(est)) ? 'p' : (/CANCEL/.test(norm(est)) ? 'c' : '');
    const act = r.TIPO_REG === 'ACTUALIZACION';
    return `<button class="ot" data-id="${esc(r.REG_ID)}"><div class="r1"><span class="num">OT ${esc(r['FOLIO DE OT'])}</span><span class="st ${cls}">${esc(est || (act ? 'ACTUALIZACIÓN' : 'SIN ESTATUS'))}</span></div>
      <div class="d">${act ? 'Actualización · ' : ''}${esc([r.RESPONSABLE, r['TIPO DE SERVICIO'], fechaCorta(r['FECHA DE ASIGNACION'])].filter(Boolean).join(' · '))}${r.CAPTURO ? ' · por ' + esc(r.CAPTURO) : ''}</div></button>`;
  }).join('') || (extra ? '' : '<div class="empty">No hay registros que coincidan.</div>'));
}

/* ---------- vistas ---------- */
function ver(v) {
  $('#vCaptura').hidden = v !== 'captura'; $('#vBuscar').hidden = v !== 'buscar'; $('#bar').hidden = v !== 'captura';
  $$('#tabs button').forEach(b => b.setAttribute('aria-selected', b.dataset.v === v));
  if (v === 'buscar') pintarLista();
}
async function refrescar() {
  try {
    await cargar();
    if (!$('#vBuscar').hidden) pintarLista();
    if (modo.tipo === 'nuevo' && document.activeElement !== $('#folio') && !guardando && S.maxFolio) {
      $('#folio').value = String(S.maxFolio + 1);
      $('#modo').innerHTML = `Nueva OT · folio sugerido: el siguiente al último registrado (${S.maxFolio}). Cámbialo si no corresponde.`;
    }
  } catch (e) { console.warn(e); }
}
function setup(html) {
  $('#vSetup').innerHTML = html; $('#vSetup').hidden = false;
  ['#vCaptura', '#vBuscar', '#bar', '#tabs'].forEach(s => $(s).hidden = true);
}
function pantallaSinConfig() {
  setup(`<h2>Falta el enlace de instalación</h2>
  <p>Abre esta app desde el enlace de instalación que te mandó tu jefe (es largo y trae <b>cfg=</b>). Solo se hace una vez por teléfono.</p>
  <p class="muted">O pega aquí el enlace completo o solo el <b>código de instalación</b> (empieza con eyJ):</p>
  <input id="sUrl" inputmode="url" placeholder="eyJ…">
  <button class="btn pri" id="sGo" type="button" style="width:100%;margin-top:12px">Conectar</button>`);
  $('#sGo').onclick = () => { const u = $('#sUrl').value.trim(); const m = /(eyJ[A-Za-z0-9_\-+\/=]{20,})/.exec(u.replace(/\s+/g, '')); if (!m) { toast('No encontré el código de instalación (empieza con eyJ).', true); return; } location.replace(location.pathname + '?cfg=' + m[1]); };
}
function pedirNombre() {
  const prev = LS.get('sg_quien', '');
  setup(`<h2>¿Quién captura?</h2><p>Tu nombre queda registrado en cada OT que guardes desde este teléfono.</p>
  <label for="sQuien">Nombre</label><input id="sQuien" value="${esc(prev)}" placeholder="Ej. MARIANA">
  <button class="btn pri" id="sGo" type="button" style="width:100%;margin-top:12px">Continuar</button>`);
  $('#sGo').onclick = () => { const n = clean($('#sQuien').value).toUpperCase(); if (!n) { toast('Escribe tu nombre.', true); return; } LS.set('sg_quien', n); arrancar(); };
}
function pantallaAjustes() {
  setup(`<h2>Ajustes</h2>
  <p><b>Captura:</b> ${esc(LS.get('sg_quien', '—'))}<br><b>Registros en la app:</b> ${S.regs.length}<br>
  <b>Última vez que el Excel tomó los datos:</b> ${S.ultimaSync ? esc(new Date(S.ultimaSync).toLocaleString('es-MX')) : 'todavía no'}</p>
  <div class="grid">
    <button class="btn sec" id="aVolver" type="button">Volver</button>
    <button class="btn sec" id="aRecargar" type="button">Recargar listas y registros</button>
    <button class="btn sec" id="aNombre" type="button">Cambiar nombre</button>
  </div>`);
  $('#aVolver').onclick = () => arrancar();
  $('#aRecargar').onclick = async () => { try { await cargar(); pintarListas(); toast('Datos actualizados'); arrancar(); } catch (e) { toast(e.message, true); } };
  $('#aNombre').onclick = () => pedirNombre();
}
function arrancar() {
  $('#vSetup').hidden = true; $('#tabs').hidden = false; $('#btnAjustes').hidden = false;
  if (!arrancar.ya) { pintarListas(); nuevo(); arrancar.ya = true; }
  ver('captura'); enviarCola();
}

async function main() {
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
    if (e.target.closest('[data-nueva]')) { nuevo(); scrollTo(0, 0); }
    const ot = e.target.closest('.ot[data-id]'); if (ot) { const r = S.regs.find(x => x.REG_ID === ot.dataset.id); if (r) (r.TIPO_REG === 'ALTA' ? editar(r) : actualizarDeMatriz(r['FOLIO DE OT'])); }
    const ac = e.target.closest('.ot[data-act]'); if (ac) actualizarDeMatriz(ac.dataset.act);
    const fb = e.target.closest('#fil button'); if (fb) { filtro = fb.dataset.f; $$('#fil button').forEach(x => x.setAttribute('aria-pressed', x === fb)); pintarLista(); }
  });
  $('#q').oninput = pintarLista;
  window.addEventListener('online', enviarCola);
  document.addEventListener('visibilitychange', () => { if (!document.hidden && SRV && arrancar.ya) { enviarCola(); refrescar(); } });
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});

  leerCfgDelEnlace();
  SRV = LS.get('sg_srv', null);
  if (!SRV) { pantallaSinConfig(); return; }
  const hayCache = desdeCache();
  if (!hayCache) setup('<p><span class="spin"></span> Conectando…</p>');
  try { await cargar(); }
  catch (e) {
    if (!hayCache) { setup(`<p class="err">${esc(e.offline ? 'Sin conexión. Conéctate a internet la primera vez para cargar las listas.' : 'No pude conectar: ' + e.message)}</p><button class="btn sec" onclick="location.reload()">Reintentar</button>`); return; }
    toast(e.offline ? 'Sin señal: trabajando con los datos guardados en el teléfono.' : 'No pude actualizar: ' + e.message, true);
  }
  if (!LS.get('sg_quien', '')) { pedirNombre(); return; }
  arrancar();
}
main();
