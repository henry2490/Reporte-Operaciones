/**
 * app.js — Motor principal del Reporte Diario Mina Julcani
 * COPSEM — Funciona 100% offline, abriendo index.html directamente
 */

// ─── STORAGE ──────────────────────────────────────────────────────────────────
const DB = {
  KEYS: {
    header:     'rdm_header',
    avances:    'rdm_avances',
    produccion: 'rdm_produccion',
    tareo:      'rdm_tareo',
    seguridad:  'rdm_seguridad',
    equipos:    'rdm_equipos',
    relevo:     'rdm_relevo',
  },
  get(key)        { try { return JSON.parse(localStorage.getItem(key)) } catch { return null } },
  set(key, val)   { localStorage.setItem(key, JSON.stringify(val)) },
  getList(key)    { return DB.get(key) || [] },
  addItem(key, item) {
    const list = DB.getList(key);
    item._id  = Date.now() + '_' + Math.random().toString(36).slice(2,6);
    item._ts  = new Date().toISOString();
    item._syncStatus = 'pendiente';
    list.push(item);
    DB.set(key, list);
    return item;
  },
  removeItem(key, id) {
    const list = DB.getList(key).filter(i => i._id !== id);
    DB.set(key, list);
  },
  clearAll() {
    Object.values(DB.KEYS).forEach(k => localStorage.removeItem(k));
  },
};

// ─── TOAST ────────────────────────────────────────────────────────────────────
function toast(msg, type = 'info') {
  const el = document.getElementById('toast');
  if (!el) return;
  el.textContent = msg;
  el.style.background = type === 'error' ? '#d73a49' : type === 'success' ? '#22863a' : '#1a2240';
  el.classList.add('show');
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.remove('show'), 3200);
}

// ─── NAVEGACIÓN ───────────────────────────────────────────────────────────────
function initNav() {
  document.querySelectorAll('.nav-item[data-view]').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.nav-item').forEach(b => b.classList.remove('active'));
      document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
      btn.classList.add('active');
      const view = document.getElementById(btn.dataset.view);
      if (view) {
        view.classList.add('active');
        if (btn.dataset.view === 'dashboard') renderDashboard();
        if (btn.dataset.view === 'datos')     renderDataTables();
        // Re-poblar selects al cambiar de vista (por si el DOM cambió)
        if (window.Maestros) window.Maestros.poblarSelects();
        else _poblarSelectsEmergencia?.();
      }
    });
  });
}

// ─── ESTADO DE CONEXIÓN ───────────────────────────────────────────────────────
let _simulateOffline = false;

function isOnline() { return navigator.onLine && !_simulateOffline; }

function updateConnUI() {
  const online  = isOnline();
  const dot     = document.getElementById('connDot');
  const label   = document.getElementById('connLabel');
  const badge   = document.getElementById('connectionBadge');
  const btn     = document.getElementById('toggleOffline');

  if (!online) {
    if (dot)   { dot.className = 'conn-dot offline'; }
    if (label)   label.textContent = 'Sin internet';
    if (badge) { badge.textContent = '⚡ Offline'; badge.className = 'badge badge-warn'; }
    if (btn)   { btn.textContent = 'Salir de offline'; btn.classList.add('is-offline'); }
  } else if (window.SP?.isAvailable()) {
    if (dot)   { dot.className = 'conn-dot sp'; }
    if (label)   label.textContent = 'SharePoint OK';
    if (badge) { badge.textContent = '✓ SharePoint'; badge.className = 'badge badge-success'; }
    if (btn)   { btn.textContent = 'Simular offline'; btn.classList.remove('is-offline'); }
  } else {
    if (dot)   { dot.className = 'conn-dot online'; }
    if (label)   label.textContent = 'Online (local)';
    if (badge) { badge.textContent = 'Online'; badge.className = 'badge badge-info'; }
    if (btn)   { btn.textContent = 'Simular offline'; btn.classList.remove('is-offline'); }
  }
  updatePendingBadge();
}

document.getElementById('toggleOffline')?.addEventListener('click', () => {
  _simulateOffline = !_simulateOffline;
  updateConnUI();
  toast(_simulateOffline ? '⛏ Modo offline activado — simulando interior mina' : '📶 Modo online restaurado');
});

window.addEventListener('online',  updateConnUI);
window.addEventListener('offline', updateConnUI);

function updatePendingBadge() {
  let pending = 0;
  Object.values(DB.KEYS).forEach(k => {
    if (k !== DB.KEYS.header) {
      pending += DB.getList(k).filter(i => i._syncStatus === 'pendiente').length;
    }
  });
  const badge = document.getElementById('pendingBadge');
  if (badge) {
    badge.textContent = `Pendientes: ${pending}`;
    badge.className   = pending > 0 ? 'badge badge-warn' : 'badge badge-neutral';
  }
}

// ─── CABECERA ─────────────────────────────────────────────────────────────────
function initHeader() {
  const form = document.getElementById('headerForm');
  if (!form) return;

  // Restaurar cabecera guardada
  const saved = DB.get(DB.KEYS.header);
  if (saved) {
    Object.entries(saved).forEach(([k, v]) => {
      const el = form.querySelector(`[name="${k}"]`);
      if (el) el.value = v;
    });
    updateHeaderUI(saved);
  } else {
    // Fecha de hoy por defecto
    const fechaEl = form.querySelector('[name="fecha"]');
    if (fechaEl) fechaEl.value = new Date().toISOString().split('T')[0];
  }

  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.estado = 'Borrador';
    DB.set(DB.KEYS.header, data);
    window.currentCabecera = data;
    updateHeaderUI(data);
    // Re-poblar selects filtrados por mina/guardia
    if (window.Maestros) window.Maestros.poblarSelects();
    toast('✓ Cabecera guardada', 'success');
  });

  // Re-poblar al cambiar unidad (filtra minas), mina (filtra labores) o guardia (filtra trabajadores)
  ['unidad', 'mina', 'guardia'].forEach(campo => {
    form.querySelector(`[name="${campo}"]`)?.addEventListener('change', () => {
      if (window.Maestros) window.Maestros.poblarSelects();
      else _poblarSelectsEmergencia?.();
    });
    form.querySelector(`[name="${campo}"]`)?.addEventListener('input', () => {
      if (window.Maestros) window.Maestros.poblarSelects();
      else _poblarSelectsEmergencia?.();
    });
  });
}

function updateHeaderUI(data) {
  window.currentCabecera = data;
  const reportStr = `${data.mina} · ${data.fecha} · ${data.turno} · Guardia ${data.guardia}`;
  const el = document.getElementById('metricReport');
  if (el) el.textContent = reportStr;
  const state = document.getElementById('reportState');
  if (state) {
    state.textContent = data.estado || 'Borrador';
    state.className   = data.estado === 'En Revisión' ? 'badge badge-gold'
                      : data.estado === 'Aprobado'    ? 'badge badge-success'
                      : 'badge badge-neutral';
  }
}

// ─── RENDER DE LISTA GENÉRICA ─────────────────────────────────────────────────
function renderList(containerId, items, renderFn) {
  const el = document.getElementById(containerId);
  if (!el) return;
  if (!items.length) {
    el.innerHTML = '<p style="color:var(--gray-400);font-size:13px;padding:8px 0">Sin registros aún.</p>';
    return;
  }
  el.innerHTML = items.map((item, i) => `
    <div class="record-item">
      <div class="info">${renderFn(item, i)}</div>
      <button class="del-btn" data-id="${item._id}" title="Eliminar">
        <svg width="16" height="16" viewBox="0 0 20 20" fill="currentColor">
          <path fill-rule="evenodd" d="M9 2a1 1 0 00-.894.553L7.382 4H4a1 1 0 000 2v10a2 2 0 002 2h8a2 2 0 002-2V6a1 1 0 100-2h-3.382l-.724-1.447A1 1 0 0011 2H9zm-3 6a1 1 0 012 0v6a1 1 0 11-2 0V8zm4 0a1 1 0 012 0v6a1 1 0 11-2 0V8z" clip-rule="evenodd"/>
        </svg>
      </button>
    </div>
  `).join('');
}

function attachDeleteHandlers(containerId, storageKey, renderFn) {
  document.getElementById(containerId)?.addEventListener('click', e => {
    const btn = e.target.closest('.del-btn');
    if (!btn) return;
    DB.removeItem(storageKey, btn.dataset.id);
    renderFn();
    updateMetrics();
    updatePendingBadge();
    toast('Registro eliminado');
  });
}

// ─── AVANCES ─────────────────────────────────────────────────────────────────
function renderAvances() {
  const items = DB.getList(DB.KEYS.avances);
  renderList('avancesList', items, item => `
    <strong>${item.nivel} — ${item.labor}</strong>
    <span>Prog: ${item.programa} m · Ejec: <b>${item.ejecutado} m</b> · ${item.tipo} · ${item.material}
    ${item.desvio && item.desvio !== 'Sin desvío' ? `· <span style="color:var(--orange)">⚠ ${item.desvio}</span>` : ''}</span>
  `);
}

function initAvances() {
  const form = document.getElementById('avanceForm');
  if (!form) return;
  renderAvances();
  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.cabeceraId = DB.get(DB.KEYS.header)?._id || '';
    DB.addItem(DB.KEYS.avances, data);
    form.reset();
    if (window.Maestros) window.Maestros.poblarSelects();
    renderAvances();
    updateMetrics();
    updatePendingBadge();
    toast('✓ Avance registrado', 'success');
  });
  attachDeleteHandlers('avancesList', DB.KEYS.avances, renderAvances);
}

// ─── PRODUCCIÓN ───────────────────────────────────────────────────────────────
function renderProduccion() {
  const items = DB.getList(DB.KEYS.produccion);
  renderList('produccionList', items, item => `
    <strong>${item.nivel} — ${item.labor}</strong>
    <span>Prog: ${item.programa} TMH · Ejec: <b>${item.ejecutado} TMH</b> · ${item.tipo} · ${item.material}
    ${item.desvio && item.desvio !== 'Sin desvío' ? `· <span style="color:var(--orange)">⚠ ${item.desvio}</span>` : ''}</span>
  `);
}

function initProduccion() {
  const form = document.getElementById('produccionForm');
  if (!form) return;
  renderProduccion();
  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.cabeceraId = DB.get(DB.KEYS.header)?._id || '';
    DB.addItem(DB.KEYS.produccion, data);
    form.reset();
    if (window.Maestros) window.Maestros.poblarSelects();
    renderProduccion();
    updateMetrics();
    updatePendingBadge();
    toast('✓ Producción registrada', 'success');
  });
  attachDeleteHandlers('produccionList', DB.KEYS.produccion, renderProduccion);
}

// ─── TAREO ────────────────────────────────────────────────────────────────────
const ASISTENCIA_COLOR = {
  'Trabajo': 'badge-success', 'Falta': 'badge-danger', 'DM': 'badge-warn',
  'Descanso': 'badge-neutral', 'Vacaciones': 'badge-info', 'Licencia': 'badge-neutral',
};

function renderTareo() {
  const items = DB.getList(DB.KEYS.tareo);
  renderList('tareoList', items, item => `
    <strong>${item.trabajador}</strong>
    <span>${item.area} · <span class="badge ${ASISTENCIA_COLOR[item.asistencia]||'badge-neutral'}" style="padding:1px 7px;font-size:11px">${item.asistencia}</span>
    ${+item.horasExtra > 0 ? `· HE: ${item.horasExtra}h` : ''}</span>
  `);
}

function initTareo() {
  const form = document.getElementById('tareoForm');
  if (!form) return;
  renderTareo();
  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.cabeceraId = DB.get(DB.KEYS.header)?._id || '';
    DB.addItem(DB.KEYS.tareo, data);
    form.reset();
    if (window.Maestros) window.Maestros.poblarSelects();
    renderTareo();
    updateMetrics();
    updatePendingBadge();
    toast('✓ Tareo registrado', 'success');
  });
  attachDeleteHandlers('tareoList', DB.KEYS.tareo, renderTareo);
}

// ─── SEGURIDAD ────────────────────────────────────────────────────────────────
const SEV_CLASS = {
  'Bajo': 'sev-bajo', 'Medio': 'sev-medio', 'Alto': 'sev-alto', 'Critico': 'sev-critico',
};

function renderSeguridad() {
  const items = DB.getList(DB.KEYS.seguridad);
  renderList('seguridadList', items, item => `
    <strong>${item.tipo} — ${item.ubicacion}</strong>
    <span>
      <span class="badge ${SEV_CLASS[item.severidad]||''}" style="padding:1px 7px;font-size:11px">${item.severidad}</span>
      ${item.responsable ? `· ${item.responsable}` : ''}
    </span>
    <span style="color:var(--gray-600);font-size:12px">${item.descripcion}</span>
  `);
}

function initSeguridad() {
  const form = document.getElementById('seguridadForm');
  if (!form) return;
  renderSeguridad();
  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.cabeceraId = DB.get(DB.KEYS.header)?._id || '';
    DB.addItem(DB.KEYS.seguridad, data);
    form.reset();
    renderSeguridad();
    updateMetrics();
    updatePendingBadge();
    // Alerta automática si es crítico
    if (data.severidad === 'Critico') {
      toast('🚨 EVENTO CRÍTICO registrado — se alertará al supervisor al sincronizar', 'error');
    } else {
      toast('✓ Evento de seguridad registrado', 'success');
    }
  });
  attachDeleteHandlers('seguridadList', DB.KEYS.seguridad, renderSeguridad);
}

// ─── EQUIPOS ──────────────────────────────────────────────────────────────────
const ESTADO_CLASS = {
  'Operativo': 'badge-success', 'Parado': 'badge-danger',
  'Mantenimiento': 'badge-warn', 'Sin uso': 'badge-neutral',
};

function renderEquipos() {
  const items = DB.getList(DB.KEYS.equipos);
  renderList('equiposList', items, item => {
    const horas = (+item.fin || 0) - (+item.inicio || 0);
    return `
      <strong>${item.equipo}</strong>
      <span>
        <span class="badge ${ESTADO_CLASS[item.estado]||''}" style="padding:1px 7px;font-size:11px">${item.estado}</span>
        ${horas > 0 ? `· ${horas.toFixed(1)}h operado` : ''}
        ${item.motivo ? `· ${item.motivo}` : ''}
      </span>
    `;
  });
}

function initEquipos() {
  const form = document.getElementById('equipoForm');
  if (!form) return;
  renderEquipos();
  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.cabeceraId = DB.get(DB.KEYS.header)?._id || '';
    DB.addItem(DB.KEYS.equipos, data);
    form.reset();
    if (window.Maestros) window.Maestros.poblarSelects();
    renderEquipos();
    updatePendingBadge();
    toast('✓ Equipo registrado', 'success');
  });
  attachDeleteHandlers('equiposList', DB.KEYS.equipos, renderEquipos);
}

// ─── RELEVO ───────────────────────────────────────────────────────────────────
const PRIO_CLASS = {
  'Baja': 'prio-baja', 'Media': 'prio-media', 'Alta': 'prio-alta', 'Critica': 'prio-critica',
};

function renderRelevo() {
  const items = DB.getList(DB.KEYS.relevo);
  renderList('relevoList', items, item => `
    <strong>
      <span class="badge ${PRIO_CLASS[item.prioridad]||''}" style="padding:1px 7px;font-size:11px;margin-right:6px">${item.prioridad}</span>
      ${item.responsable || 'Sin responsable'}
    </strong>
    <span>${item.pendiente}</span>
  `);
}

function initRelevo() {
  const form = document.getElementById('relevoForm');
  if (!form) return;
  renderRelevo();
  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(form));
    data.cabeceraId = DB.get(DB.KEYS.header)?._id || '';
    DB.addItem(DB.KEYS.relevo, data);
    form.reset();
    renderRelevo();
    updatePendingBadge();
    toast('✓ Pendiente de relevo registrado', 'success');
  });
  attachDeleteHandlers('relevoList', DB.KEYS.relevo, renderRelevo);
}

// ─── MÉTRICAS ─────────────────────────────────────────────────────────────────
function updateMetrics() {
  const avances   = DB.getList(DB.KEYS.avances);
  const produccion = DB.getList(DB.KEYS.produccion);
  const seguridad = DB.getList(DB.KEYS.seguridad);

  const totalAvance = avances.reduce((s, i) => s + (+i.ejecutado || 0), 0);
  const totalProd   = produccion.reduce((s, i) => s + (+i.ejecutado || 0), 0);
  const alertas     = seguridad.filter(i => i.severidad === 'Alto' || i.severidad === 'Critico').length;

  const el = (id) => document.getElementById(id);
  if (el('metricAvance'))    el('metricAvance').innerHTML = `${totalAvance.toFixed(2)} <small style="font-size:14px;font-weight:500">m</small>`;
  if (el('metricProduccion')) el('metricProduccion').textContent = totalProd.toFixed(2);
  if (el('metricAlertas'))   el('metricAlertas').textContent = alertas;
}

// ─── DASHBOARD ────────────────────────────────────────────────────────────────
function renderDashboard() {
  const avances    = DB.getList(DB.KEYS.avances);
  const produccion = DB.getList(DB.KEYS.produccion);
  const tareo      = DB.getList(DB.KEYS.tareo);
  const seguridad  = DB.getList(DB.KEYS.seguridad);
  const equipos    = DB.getList(DB.KEYS.equipos);
  const relevo     = DB.getList(DB.KEYS.relevo);

  const totalReg = avances.length + produccion.length + tareo.length + seguridad.length + equipos.length;
  const totalProgAv  = avances.reduce((s, i) => s + (+i.programa  || 0), 0);
  const totalEjecAv  = avances.reduce((s, i) => s + (+i.ejecutado || 0), 0);
  const totalProgPr  = produccion.reduce((s, i) => s + (+i.programa  || 0), 0);
  const totalEjecPr  = produccion.reduce((s, i) => s + (+i.ejecutado || 0), 0);
  const trabajaron   = tareo.filter(i => i.asistencia === 'Trabajo').length;

  const pctAv = totalProgAv  > 0 ? Math.round(totalEjecAv  / totalProgAv  * 100) : 0;
  const pctPr = totalProgPr  > 0 ? Math.round(totalEjecPr  / totalProgPr  * 100) : 0;

  const set = (id, v) => { const e = document.getElementById(id); if(e) e.textContent = v; };
  set('dashRecords',      totalReg);
  set('dashAvancePct',    pctAv + '%');
  set('dashProduccionPct', pctPr + '%');
  set('dashTareo',        trabajaron);

  // Operación
  const opEl = document.getElementById('dashboardOperacion');
  if (opEl) opEl.innerHTML = avances.length
    ? avances.map(i => `<div>▸ ${i.nivel} / ${i.labor}: ${i.ejecutado}/${i.programa} m</div>`).join('')
    : '<div style="color:var(--gray-400)">Sin avances registrados</div>';

  // Seguridad y equipos
  const sevEl = document.getElementById('dashboardSeguridad');
  if (sevEl) {
    const sevHtml = seguridad.length
      ? seguridad.map(i => `<div><span class="badge ${SEV_CLASS[i.severidad]}" style="padding:1px 6px;font-size:11px">${i.severidad}</span> ${i.tipo} — ${i.ubicacion}</div>`).join('')
      : '<div style="color:var(--gray-400)">Sin eventos de seguridad</div>';
    const eqHtml = equipos.length
      ? equipos.map(i => `<div><span class="badge ${ESTADO_CLASS[i.estado]}" style="padding:1px 6px;font-size:11px">${i.estado}</span> ${i.equipo}</div>`).join('')
      : '';
    sevEl.innerHTML = sevHtml + (eqHtml ? '<hr style="margin:8px 0;border-color:var(--gray-100)">' + eqHtml : '');
  }

  // Tareo
  const tarEl = document.getElementById('dashboardTareo');
  if (tarEl) {
    const grupos = tareo.reduce((acc, i) => { acc[i.asistencia] = (acc[i.asistencia]||0)+1; return acc; }, {});
    tarEl.innerHTML = tareo.length
      ? Object.entries(grupos).map(([k,v]) => `<div><span class="badge ${ASISTENCIA_COLOR[k]||'badge-neutral'}" style="padding:1px 6px;font-size:11px">${k}</span> ${v} persona${v>1?'s':''}</div>`).join('')
      : '<div style="color:var(--gray-400)">Sin tareo registrado</div>';
  }

  // Desvíos
  const devEl = document.getElementById('dashboardDesvios');
  if (devEl) {
    const todos  = [...avances, ...produccion].map(i => i.desvio).filter(d => d && d !== 'Sin desvío');
    const conteo = todos.reduce((acc, d) => { acc[d] = (acc[d]||0)+1; return acc; }, {});
    const sorted = Object.entries(conteo).sort((a,b) => b[1]-a[1]);
    devEl.innerHTML = sorted.length
      ? sorted.map(([d,n]) => `<div>⚠ ${d} <b>(${n})</b></div>`).join('')
      : '<div style="color:var(--gray-400)">Sin desvíos registrados</div>';
  }

  // Resumen
  const sumEl = document.getElementById('dashboardSummary');
  if (sumEl) {
    const cab = DB.get(DB.KEYS.header);
    sumEl.textContent = cab
      ? `Guardia ${cab.guardia} · ${cab.mina} · ${cab.fecha} · ${cab.turno} — Jefe: ${cab.jefe}`
      : 'Sin cabecera de guardia. Ir a Cabecera para iniciar el reporte.';
  }
}

// ─── DATOS (tabla de registros locales) ──────────────────────────────────────
function renderDataTables() {
  const container = document.getElementById('dataTables');
  if (!container) return;

  const modules = [
    { key: DB.KEYS.avances,    name: 'Avances',    cols: ['nivel','labor','programa','ejecutado','tipo','material','desvio'] },
    { key: DB.KEYS.produccion, name: 'Producción', cols: ['nivel','labor','programa','ejecutado','tipo','material','desvio'] },
    { key: DB.KEYS.tareo,      name: 'Tareo',       cols: ['trabajador','area','asistencia','horasExtra'] },
    { key: DB.KEYS.seguridad,  name: 'Seguridad',   cols: ['tipo','severidad','ubicacion','responsable','descripcion'] },
    { key: DB.KEYS.equipos,    name: 'Equipos',     cols: ['equipo','estado','inicio','fin','motivo'] },
    { key: DB.KEYS.relevo,     name: 'Relevo',      cols: ['prioridad','responsable','pendiente'] },
  ];

  let totalReg = 0;
  container.innerHTML = modules.map(({ key, name, cols }) => {
    const items = DB.getList(key);
    totalReg += items.length;
    if (!items.length) return `<h3>${name} <span style="color:var(--gray-400);font-weight:400;font-size:12px">(0 registros)</span></h3>`;
    const headers = cols.map(c => `<th>${c}</th>`).join('');
    const rows = items.map(item => `
      <tr>
        ${cols.map(c => `<td>${item[c] ?? ''}</td>`).join('')}
        <td><span class="badge ${item._syncStatus==='synced'?'badge-success':'badge-warn'}" style="padding:1px 6px;font-size:10px">${item._syncStatus||'pendiente'}</span></td>
      </tr>
    `).join('');
    return `
      <h3>${name} <span style="color:var(--gray-400);font-weight:400;font-size:12px">(${items.length} registros)</span></h3>
      <table>
        <thead><tr>${headers}<th>estado</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    `;
  }).join('');

  const sumEl = document.getElementById('dataSummary');
  if (sumEl) sumEl.textContent = `${totalReg} registros almacenados en este dispositivo.`;
}

// ─── EXPORT CSV ───────────────────────────────────────────────────────────────
function exportCSV() {
  const cab    = DB.get(DB.KEYS.header) || {};
  const prefix = `${cab.mina||'Julcani'}_${cab.fecha||'sin-fecha'}_G${cab.guardia||'X'}`;

  const modules = [
    { key: DB.KEYS.avances,    name: 'Avances',    cols: ['nivel','labor','programa','ejecutado','tipo','material','desvio','detalle'] },
    { key: DB.KEYS.produccion, name: 'Produccion', cols: ['nivel','labor','programa','ejecutado','tipo','material','desvio','detalle'] },
    { key: DB.KEYS.tareo,      name: 'Tareo',       cols: ['trabajador','area','asistencia','horasExtra','motivo'] },
    { key: DB.KEYS.seguridad,  name: 'Seguridad',   cols: ['tipo','severidad','ubicacion','responsable','descripcion','accion'] },
    { key: DB.KEYS.equipos,    name: 'Equipos',     cols: ['equipo','estado','inicio','fin','motivo'] },
    { key: DB.KEYS.relevo,     name: 'Relevo',      cols: ['prioridad','responsable','pendiente'] },
  ];

  // CSV combinado con todos los módulos (una hoja)
  let csvContent = '﻿'; // BOM para Excel con acentos
  modules.forEach(({ key, name, cols }) => {
    const items = DB.getList(key);
    if (!items.length) return;
    csvContent += `\n[${name}]\n`;
    // Header meta
    csvContent += `Mina,${cab.mina||''}\nFecha,${cab.fecha||''}\nTurno,${cab.turno||''}\nGuardia,${cab.guardia||''}\nJefe,${cab.jefe||''}\n\n`;
    // Columnas
    csvContent += ['Fecha','Turno','Guardia','Mina', ...cols].join(',') + '\n';
    items.forEach(item => {
      const row = [cab.fecha||'', cab.turno||'', cab.guardia||'', cab.mina||'',
        ...cols.map(c => `"${String(item[c]||'').replace(/"/g,'""')}"`)
      ];
      csvContent += row.join(',') + '\n';
    });
  });

  downloadFile(`RDM_${prefix}.csv`, csvContent, 'text/csv;charset=utf-8');
  toast('✓ CSV exportado — listo para Power BI', 'success');
}

// ─── EXPORT JSON ─────────────────────────────────────────────────────────────
function exportJSON() {
  const backup = {
    exportedAt: new Date().toISOString(),
    cabecera:   DB.get(DB.KEYS.header),
    avances:    DB.getList(DB.KEYS.avances),
    produccion: DB.getList(DB.KEYS.produccion),
    tareo:      DB.getList(DB.KEYS.tareo),
    seguridad:  DB.getList(DB.KEYS.seguridad),
    equipos:    DB.getList(DB.KEYS.equipos),
    relevo:     DB.getList(DB.KEYS.relevo),
  };
  const cab    = DB.get(DB.KEYS.header) || {};
  const prefix = `${cab.mina||'Julcani'}_${cab.fecha||new Date().toISOString().split('T')[0]}`;
  downloadFile(`RDM_${prefix}.json`, JSON.stringify(backup, null, 2), 'application/json');
  toast('✓ JSON exportado como respaldo', 'success');
}

function downloadFile(filename, content, mime) {
  const blob = new Blob([content], { type: mime });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  URL.revokeObjectURL(url);
}

// ─── SEED DATA (15 registros demo) ───────────────────────────────────────────
function seedDemoData() {
  if (!DB.get(DB.KEYS.header)) {
    const today = new Date().toISOString().split('T')[0];
    DB.set(DB.KEYS.header, { unidad:'Julcani', mina:'Acchilla', fecha:today, turno:'Dia', guardia:'A', jefe:'Carlos Quispe', supervisor:'Ing. Ramirez', estado:'Borrador', observaciones:'Guardia demo generada para prueba.' });
    updateHeaderUI(DB.get(DB.KEYS.header));
  }

  const labores  = ['Frente 420-N','Galería 420-E','Tajeo 460-A','Crucero 440','Bypass 440'];
  const desvios  = ['Sin desvío','Falla geológica','Equipo averiado','Falta de material'];
  const equipos  = ['Jack Leg JL-01','Jack Leg JL-02','Scooptram SC-01','Volquete VQ-01'];
  const trabajadores = ['Carlos Quispe','Juan Flores','Pedro Mamani','Luis Condori','Marco Turpo','Abel Catacora','Hector Lazo','Felix Ramos'];
  const rnd = (arr) => arr[Math.floor(Math.random() * arr.length)];
  const n   = (min, max) => +(min + Math.random() * (max - min)).toFixed(2);

  for (let i = 0; i < 5; i++) {
    DB.addItem(DB.KEYS.avances, { nivel: `${420 + i*20}`, labor: rnd(labores), programa: n(2,4), ejecutado: n(1.5,4), tipo:'Frente', material:'Mineral', desvio: rnd(desvios), detalle:'' });
    DB.addItem(DB.KEYS.produccion, { nivel:`${420+i*20}`, labor:rnd(labores), programa:n(30,60), ejecutado:n(20,60), tipo:'Realce', material:'Mineral', desvio:rnd(desvios), detalle:'' });
    DB.addItem(DB.KEYS.tareo, { trabajador:rnd(trabajadores), area:'Mina', asistencia:i<4?'Trabajo':'Falta', horasExtra:i===2?2:0, motivo:'' });
  }
  DB.addItem(DB.KEYS.seguridad, { tipo:'Observacion', severidad:'Medio', ubicacion:'Nivel 420', responsable:'Luis Condori', descripcion:'Piso resbaladizo por filtración de agua.', accion:'Se colocó arena y se notificó a mantenimiento.' });
  DB.addItem(DB.KEYS.seguridad, { tipo:'Incidente', severidad:'Alto', ubicacion:'Tajeo 460-A', responsable:'Jefe de guardia', descripcion:'Disparo fallido en zona de realce.', accion:'Se acordonó la zona y se reportó al supervisor de turno.' });
  DB.addItem(DB.KEYS.equipos, { equipo:'Jack Leg JL-01', estado:'Operativo', inicio:'1240.5', fin:'1248.0', motivo:'' });
  DB.addItem(DB.KEYS.equipos, { equipo:'Scooptram SC-01', estado:'Mantenimiento', inicio:'', fin:'', motivo:'Cambio de neumático trasero.' });
  DB.addItem(DB.KEYS.relevo, { prioridad:'Alta', responsable:'Guardia B - Jefe Catacora', pendiente:'Continuar limpieza en Tajeo 460-A. El disparo quedó pendiente de ventilación.' });

  renderAvances(); renderProduccion(); renderTareo();
  renderSeguridad(); renderEquipos(); renderRelevo();
  updateMetrics(); updatePendingBadge();
  toast('✓ 15 datos demo cargados', 'success');
}

// ─── LIMPIAR DEMO ─────────────────────────────────────────────────────────────
function clearDemo() {
  if (!confirm('¿Eliminar TODOS los datos guardados en este dispositivo?')) return;
  DB.clearAll();
  renderAvances(); renderProduccion(); renderTareo();
  renderSeguridad(); renderEquipos(); renderRelevo();
  updateMetrics(); updatePendingBadge();
  const el = document.getElementById('metricReport');
  if (el) el.textContent = 'Sin cabecera';
  toast('Datos eliminados', 'error');
}

// ─── SYNC ─────────────────────────────────────────────────────────────────────
function initSync() {
  document.getElementById('seedButton')    ?.addEventListener('click', seedDemoData);
  document.getElementById('exportCsvButton')?.addEventListener('click', exportCSV);
  document.getElementById('exportButton')  ?.addEventListener('click', exportJSON);
  document.getElementById('clearButton')   ?.addEventListener('click', clearDemo);

  document.getElementById('syncButton')?.addEventListener('click', async () => {
    const summary = document.getElementById('syncSummary');
    if (!window.SP?.isAvailable()) {
      if (summary) summary.innerHTML = '<span class="err">⚠ Abre la app desde SharePoint para sincronizar. Por ahora usa Exportar CSV.</span>';
      toast('Usa Exportar CSV para llevar los datos a Power BI', 'info');
      return;
    }
    if (summary) summary.textContent = 'Subiendo a SharePoint…';
    try {
      const result = await SP.syncPending((mod, total, done) => {
        if (summary) summary.textContent = `${mod}: ${done+1}/${total}…`;
      });
      if (summary) summary.innerHTML =
        `<span class="ok">✓ ${result.synced} registros subidos a SharePoint</span>` +
        (result.failed ? ` · <span class="err">${result.failed} con error</span>` : '');
      updatePendingBadge();
    } catch (e) {
      if (summary) summary.innerHTML = `<span class="err">Error: ${e.message}</span>`;
    }
  });

  document.getElementById('sendReviewButton')?.addEventListener('click', async () => {
    const summary = document.getElementById('syncSummary');
    const cab = DB.get(DB.KEYS.header);
    if (!cab) { toast('Primero crea la cabecera del reporte', 'error'); return; }

    // Cambiar estado local
    cab.estado = 'En Revisión';
    DB.set(DB.KEYS.header, cab);
    updateHeaderUI(cab);

    if (window.SP?.isAvailable() && window.currentReportSpId) {
      try {
        await SP.sendToReview(window.currentReportSpId);
        const msg = `RDM Julcani — Guardia ${cab.guardia} · ${cab.mina} · ${cab.fecha} · ${cab.turno}. Jefe: ${cab.jefe}.`;
        SP.alertTeams('✓ Reporte listo para revisión', msg, '4f72d4');
        SP.alertWhatsApp('🔔 ' + msg);
        if (summary) summary.innerHTML = '<span class="ok">✓ Enviado. Supervisor notificado en Teams y WhatsApp.</span>';
      } catch (e) {
        if (summary) summary.innerHTML = `<span class="err">Error al notificar: ${e.message}</span>`;
      }
    } else {
      if (summary) summary.innerHTML = '<span class="ok">✓ Estado cambiado a "En Revisión". Exporta el CSV para enviar al supervisor.</span>';
      toast('Estado actualizado a En Revisión', 'success');
    }
  });

  document.getElementById('refreshDataButton')?.addEventListener('click', renderDataTables);
  document.getElementById('copyDataButton')?.addEventListener('click', () => {
    const data = {
      cabecera: DB.get(DB.KEYS.header),
      avances: DB.getList(DB.KEYS.avances),
      produccion: DB.getList(DB.KEYS.produccion),
    };
    navigator.clipboard?.writeText(JSON.stringify(data, null, 2))
      .then(() => toast('JSON copiado al portapapeles', 'success'))
      .catch(() => toast('No se pudo copiar — usa Exportar JSON', 'error'));
  });
}

// ─── INIT ─────────────────────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
  initNav();
  initHeader();
  initAvances();
  initProduccion();
  initTareo();
  initSeguridad();
  initEquipos();
  initRelevo();
  initSync();
  updateMetrics();
  updateConnUI();

  // Inicializar maestros: puebla los dropdowns de Labor, Desvío, Trabajador, Equipo
  if (window.Maestros) {
    window.Maestros.init();
  } else {
    // maestros.js no cargó — usar datos de emergencia inline
    _poblarSelectsEmergencia();
  }

  // Exponer globals para sp-connector.js
  window.currentCabecera  = DB.get(DB.KEYS.header);
  window.currentReportSpId = null;

  console.log('[RDM] App iniciada. Julcani — COPSEM');
});

// Fallback si maestros.js no carga: puebla con datos mínimos hardcoded
function _poblarSelectsEmergencia() {
  const labores = ['Frente 420-N','Galería 420-E','Crucero 440','Bypass 440','Tajeo 460-A','Tajeo 460-B','Rampa 380-400','Frente Estela 300','Galería Estela 320','Tajeo Estela 340'];
  const desvios = ['Sin desvío','Falla geológica','Equipo averiado','Falta de material','Condición insegura','Falta de personal','Ventilación deficiente','Agua en labor','Orden de paralización','Otro'];
  const trabajadores = ['Carlos Quispe Huanca','Juan Flores Ccopa','Pedro Mamani Torres','Luis Condori Apaza','Marco Turpo Vilca','Rosa Huanca Lima','Abel Catacora Quispe','Hector Lazo Mendoza','Felix Ramos Cuela','Victor Coaquira Melo','Efrain Puma Ticona','Ruben Huancollo Chura','David Sucari Villca','Jorge Ccallo Roque'];
  const equipos = ['Jack Leg JL-01','Jack Leg JL-02','Jack Leg JL-03','Scooptram SC-01','Scooptram SC-02','Volquete VQ-01','Compresor CP-01','Bomba de Agua BA-01','Locomotora LO-01','Winche WI-01'];

  function fill(selector, items) {
    document.querySelectorAll(selector).forEach(el => {
      if (!el) return;
      const opts = items.map(v => `<option value="${v}">${v}</option>`).join('');
      // Input+datalist: llenar el datalist asociado
      if (el.tagName === 'INPUT' && el.list) { el.list.innerHTML = opts; }
      // Select clásico: llenar directamente
      else { el.innerHTML = opts; }
    });
  }
  fill('.laborSelect',      labores);
  fill('.desvioSelect',     desvios);
  fill('.trabajadorSelect', trabajadores);
  fill('.equipoSelect',     equipos);
  console.log('[RDM] Selects poblados con datos de emergencia.');
}
