/**
 * maestros.js — Datos Maestros desde SharePoint
 * Reporte Diario Mina Julcani — COPSEM
 * =====================================================
 * Carga los datos de referencia (labores, trabajadores, equipos, desvíos)
 * desde listas de SharePoint via Graph API.
 *
 * Estrategia offline-first:
 *   1. Al abrir la app: mostrar datos del caché IndexedDB inmediatamente
 *   2. En background: intentar actualizar desde SharePoint si hay WiFi
 *   3. Si el caché está vacío y no hay internet: usar datos de emergencia (hardcoded)
 *
 * Listas requeridas en SharePoint (crear una sola vez):
 *   - RDM_Labores       → columnas: Title, Nivel, Mina, Tipo, Activo(Si/No)
 *   - RDM_Trabajadores  → columnas: Title, DNI, Cargo, Guardia(A/B/C), Activo
 *   - RDM_Equipos_Cat   → columnas: Title, Tipo, Activo
 *   - RDM_Desvios       → columnas: Title, Activo
 *   - RDM_Minas         → columnas: Title, Unidad, Activo
 *
 * Uso en app.js:
 *   await Maestros.init();           // llamar al arrancar la app
 *   Maestros.poblarSelects();        // poblar todos los <select> del HTML
 *   const labores = Maestros.get('labores');
 */

// ─── CONFIGURACIÓN ─────────────────────────────────────────────────────────────
// Estas URLs se sincronizan con las del graph-sync.js
const MAESTROS_CONFIG = {
  SP_SITE_URL: 'https://copsem.sharepoint.com/sites/JulcaniMina',
  CACHE_TTL_MS: 8 * 60 * 60 * 1000,  // 8 horas — refrescar datos al inicio de cada turno
  IDB_NAME:    'rdm_julcani',
  IDB_VERSION: 1,
  IDB_STORE:   'maestros',
  LISTS: {
    minas:        'RDM_Minas',
    labores:      'RDM_Labores',
    trabajadores: 'RDM_Trabajadores',
    equipos:      'RDM_Equipos_Cat',
    desvios:      'RDM_Desvios',
  },
};

// ─── DATOS DE EMERGENCIA (fallback cuando no hay caché ni internet) ───────────
// IMPORTANTE: Actualizar aquí mientras no estén las listas de SharePoint.
// Una vez que SharePoint esté configurado, estos datos se ignoran automáticamente.
// ─── ESTRUCTURA DE UNIDADES ────────────────────────────────────────────────────
// Para agregar una nueva unidad minera:
//   1. Añadir la unidad en UNIDADES_MINERAS
//   2. Añadir sus minas en DATOS_EMERGENCIA.minas con unidad: 'NombreUnidad'
//   3. Añadir sus labores en DATOS_EMERGENCIA.labores con mina: 'NombreMina'
//   4. Añadir sus trabajadores con su guardia correspondiente
// Una vez conectado a SharePoint, todo esto se carga automáticamente desde las listas.

const DATOS_EMERGENCIA = {
  // Unidades mineras — aparecen en el selector "Unidad" de la cabecera
  unidades: [
    { id: 'julcani',        nombre: 'Julcani' },
    { id: 'santafilomena',  nombre: 'Santa Filomena' },
    // Añadir más unidades aquí
  ],

  // Minas por unidad — al seleccionar Unidad, solo aparecen las minas de esa unidad
  minas: [
    // ── Julcani ──
    { id: 'acchilla', nombre: 'Acchilla', unidad: 'Julcani' },
    { id: 'estela',   nombre: 'Estela',   unidad: 'Julcani' },
    // ── Santa Filomena ── (actualizar con los nombres reales)
    { id: 'sf-principal', nombre: 'Principal',  unidad: 'Santa Filomena' },
    { id: 'sf-norte',     nombre: 'Norte',       unidad: 'Santa Filomena' },
    // Añadir más minas aquí: { id: 'xxx', nombre: 'NombreMina', unidad: 'NombreUnidad' }
  ],

  labores: [
    // Formato: { id, nombre, nivel, mina }
    // ── Acchilla (Julcani) ──
    { id: 'l001', nombre: 'Frente 420-N',      nivel: '420', mina: 'Acchilla' },
    { id: 'l002', nombre: 'Galería 420-E',      nivel: '420', mina: 'Acchilla' },
    { id: 'l003', nombre: 'Crucero 440',        nivel: '440', mina: 'Acchilla' },
    { id: 'l004', nombre: 'Bypass 440',         nivel: '440', mina: 'Acchilla' },
    { id: 'l005', nombre: 'Tajeo 460-A',        nivel: '460', mina: 'Acchilla' },
    { id: 'l006', nombre: 'Tajeo 460-B',        nivel: '460', mina: 'Acchilla' },
    { id: 'l007', nombre: 'Rampa 380-400',      nivel: '380', mina: 'Acchilla' },
    // ── Estela (Julcani) ──
    { id: 'l008', nombre: 'Frente Estela 300',  nivel: '300', mina: 'Estela' },
    { id: 'l009', nombre: 'Galería Estela 320', nivel: '320', mina: 'Estela' },
    { id: 'l010', nombre: 'Tajeo Estela 340',   nivel: '340', mina: 'Estela' },
    // ── Santa Filomena Principal ── (actualizar con labores reales)
    { id: 'l011', nombre: 'Labor Principal-1',  nivel: '100', mina: 'Principal' },
    { id: 'l012', nombre: 'Labor Principal-2',  nivel: '120', mina: 'Principal' },
    // ── Santa Filomena Norte ──
    { id: 'l013', nombre: 'Labor Norte-1',      nivel: '80',  mina: 'Norte' },
    // Añadir más labores aquí
  ],
  trabajadores: [
    // Formato: { id, nombre, dni, cargo, guardia }
    { id: 't001', nombre: 'Carlos Quispe Huanca',    dni: '43210001', cargo: 'Perforista',       guardia: 'A' },
    { id: 't002', nombre: 'Juan Flores Ccopa',       dni: '43210002', cargo: 'Perforista',       guardia: 'A' },
    { id: 't003', nombre: 'Pedro Mamani Torres',     dni: '43210003', cargo: 'Ayudante Mina',    guardia: 'A' },
    { id: 't004', nombre: 'Luis Condori Apaza',      dni: '43210004', cargo: 'Carguero',         guardia: 'A' },
    { id: 't005', nombre: 'Marco Turpo Vilca',       dni: '43210005', cargo: 'Lampero',          guardia: 'A' },
    { id: 't006', nombre: 'Rosa Huanca Lima',        dni: '43210006', cargo: 'Enfermera',        guardia: 'A' },
    { id: 't007', nombre: 'Abel Catacora Quispe',    dni: '43210007', cargo: 'Perforista',       guardia: 'B' },
    { id: 't008', nombre: 'Hector Lazo Mendoza',     dni: '43210008', cargo: 'Ayudante Mina',    guardia: 'B' },
    { id: 't009', nombre: 'Felix Ramos Cuela',       dni: '43210009', cargo: 'Mecánico',         guardia: 'B' },
    { id: 't010', nombre: 'Victor Coaquira Melo',    dni: '43210010', cargo: 'Lampero',          guardia: 'B' },
    { id: 't011', nombre: 'Efrain Puma Ticona',      dni: '43210011', cargo: 'Perforista',       guardia: 'C' },
    { id: 't012', nombre: 'Ruben Huancollo Chura',   dni: '43210012', cargo: 'Ayudante Mina',    guardia: 'C' },
    { id: 't013', nombre: 'David Sucari Villca',     dni: '43210013', cargo: 'Carguero',         guardia: 'C' },
    { id: 't014', nombre: 'Jorge Ccallo Roque',      dni: '43210014', cargo: 'Electricista',     guardia: 'C' },
  ],
  equipos: [
    { id: 'e001', nombre: 'Jack Leg JL-01',    tipo: 'Perforación' },
    { id: 'e002', nombre: 'Jack Leg JL-02',    tipo: 'Perforación' },
    { id: 'e003', nombre: 'Jack Leg JL-03',    tipo: 'Perforación' },
    { id: 'e004', nombre: 'Scooptram SC-01',   tipo: 'Acarreo' },
    { id: 'e005', nombre: 'Scooptram SC-02',   tipo: 'Acarreo' },
    { id: 'e006', nombre: 'Volquete VQ-01',    tipo: 'Transporte' },
    { id: 'e007', nombre: 'Compresor CP-01',   tipo: 'Soporte' },
    { id: 'e008', nombre: 'Bomba de Agua BA-01', tipo: 'Soporte' },
    { id: 'e009', nombre: 'Locomotora LO-01',  tipo: 'Transporte' },
    { id: 'e010', nombre: 'Winche WI-01',      tipo: 'Izaje' },
  ],
  desvios: [
    { id: 'd001', nombre: 'Sin desvío' },
    { id: 'd002', nombre: 'Falla geológica' },
    { id: 'd003', nombre: 'Equipo averiado' },
    { id: 'd004', nombre: 'Falta de material' },
    { id: 'd005', nombre: 'Condición insegura' },
    { id: 'd006', nombre: 'Falta de personal' },
    { id: 'd007', nombre: 'Ventilación deficiente' },
    { id: 'd008', nombre: 'Agua en labor' },
    { id: 'd009', nombre: 'Orden de paralización' },
    { id: 'd010', nombre: 'Otro' },
  ],
};

// ─── CLASE PRINCIPAL ───────────────────────────────────────────────────────────
const Maestros = (() => {
  let _data  = null;   // Datos activos en memoria
  let _idb   = null;   // Instancia de IndexedDB

  // ── IndexedDB helpers ──────────────────────────────────────────────────────

  async function openDB() {
    if (_idb) return _idb;
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(MAESTROS_CONFIG.IDB_NAME, MAESTROS_CONFIG.IDB_VERSION);
      req.onupgradeneeded = e => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(MAESTROS_CONFIG.IDB_STORE)) {
          db.createObjectStore(MAESTROS_CONFIG.IDB_STORE);
        }
        if (!db.objectStoreNames.contains('kv')) {
          db.createObjectStore('kv');
        }
        // Store para registros pendientes de sync
        ['cabeceras','avances','produccion','tareo','seguridad','equipos','relevo'].forEach(name => {
          if (!db.objectStoreNames.contains(`rdm_${name}`)) {
            const store = db.createObjectStore(`rdm_${name}`, { keyPath: '_localId' });
            store.createIndex('syncStatus', '_syncStatus');
          }
        });
      };
      req.onsuccess = () => { _idb = req.result; resolve(_idb); };
      req.onerror   = () => reject(req.error);
    });
  }

  async function idbGet(store, key) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx  = db.transaction(store, 'readonly');
      const req = tx.objectStore(store).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror   = () => reject(req.error);
    });
  }

  async function idbPut(store, key, value) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, 'readwrite');
      tx.objectStore(store).put(value, key);
      tx.oncomplete = resolve;
      tx.onerror    = () => reject(tx.error);
    });
  }

  // ── Carga desde SharePoint ─────────────────────────────────────────────────

  async function fetchFromSharePoint() {
    // Necesita graph-sync.js cargado y usuario autenticado
    if (!window.graphSync || !window.graphSync.isAuthenticated()) {
      throw new Error('GraphSync no disponible o usuario no autenticado.');
    }

    const siteId = window.graphSync._siteId;
    if (!siteId) throw new Error('Site ID no resuelto. Llamar a graphSync.init() primero.');

    async function fetchList(listName) {
      const listId = await window.graphSync._getListId(listName);
      let   items  = [];
      let   url    = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/${listId}/items?$expand=fields&$filter=fields/Activo eq 1&$top=500`;

      // Paginación (puede haber más de 500 registros)
      while (url) {
        const page = await window.graphSync._graphRequest(url);
        items = items.concat(page.value || []);
        url   = page['@odata.nextLink'] || null;
      }
      return items.map(i => i.fields);
    }

    const [rawMinas, rawLabores, rawTrabajadores, rawEquipos, rawDesvios] = await Promise.all([
      fetchList(MAESTROS_CONFIG.LISTS.minas).catch(() => []),
      fetchList(MAESTROS_CONFIG.LISTS.labores),
      fetchList(MAESTROS_CONFIG.LISTS.trabajadores),
      fetchList(MAESTROS_CONFIG.LISTS.equipos),
      fetchList(MAESTROS_CONFIG.LISTS.desvios),
    ]);

    return {
      minas: rawMinas.length > 0
        ? rawMinas.map(f => ({ id: f.id || f.Title, nombre: f.Title, unidad: f.Unidad || 'Julcani' }))
        : DATOS_EMERGENCIA.minas,
      labores: rawLabores.map(f => ({
        id:     f.id   || f.Title,
        nombre: f.Title,
        nivel:  f.Nivel  || '',
        mina:   f.Mina   || '',
      })),
      trabajadores: rawTrabajadores.map(f => ({
        id:      f.id || f.Title,
        nombre:  f.Title,
        dni:     f.DNI     || '',
        cargo:   f.Cargo   || '',
        guardia: f.Guardia || '',
      })),
      equipos: rawEquipos.map(f => ({
        id:     f.id || f.Title,
        nombre: f.Title,
        tipo:   f.Tipo || '',
      })),
      desvios: rawDesvios.map(f => ({
        id:     f.id || f.Title,
        nombre: f.Title,
      })),
    };
  }

  // ── API pública ────────────────────────────────────────────────────────────

  /**
   * Inicializar el módulo de maestros.
   * Llamar una vez al arrancar la app, antes de renderizar los selects.
   */
  async function init() {
    // 1. Cargar desde caché (inmediato, no bloquea UI)
    const cached = await idbGet(MAESTROS_CONFIG.IDB_STORE, 'data').catch(() => null);
    const ts     = await idbGet(MAESTROS_CONFIG.IDB_STORE, 'timestamp').catch(() => 0);
    const stale  = !ts || (Date.now() - ts) > MAESTROS_CONFIG.CACHE_TTL_MS;

    if (cached) {
      _data = cached;
      console.log('[Maestros] Datos cargados desde caché IndexedDB.');
    } else {
      _data = DATOS_EMERGENCIA;
      console.log('[Maestros] Sin caché — usando datos de emergencia.');
    }

    // Poblar selects inmediatamente con lo que tenemos
    poblarSelects();

    // 2. Si hay WiFi Y los datos están desactualizados, refrescar en background
    if (navigator.onLine && stale) {
      _refreshFromSharePoint();
    }

    // 3. Escuchar mensaje del Service Worker para refrescar cuando vuelva el WiFi
    navigator.serviceWorker?.addEventListener('message', (event) => {
      if (event.data?.type === 'RDM_BACKGROUND_SYNC') {
        if (event.data.action === 'refresh_maestros') _refreshFromSharePoint();
        if (event.data.action === 'upload') {
          window.graphSync?.syncPending()
            .then(r => console.log('[Maestros→Sync] Auto-sync:', r))
            .catch(e => console.warn('[Maestros→Sync] Error:', e.message));
        }
      }
    });

    // 4. Al recuperar WiFi, refrescar datos maestros
    window.addEventListener('online', () => {
      console.log('[Maestros] WiFi detectado — refrescando maestros...');
      _refreshFromSharePoint();
    });
  }

  async function _refreshFromSharePoint() {
    try {
      const fresh = await fetchFromSharePoint();
      _data = fresh;
      await idbPut(MAESTROS_CONFIG.IDB_STORE, 'data',      fresh);
      await idbPut(MAESTROS_CONFIG.IDB_STORE, 'timestamp', Date.now());
      poblarSelects();
      console.log('[Maestros] Datos actualizados desde SharePoint.');
      _toast('Datos maestros actualizados ✓');
    } catch (err) {
      console.warn('[Maestros] No se pudo actualizar desde SharePoint:', err.message);
      // Silencioso — el caché sigue funcionando
    }
  }

  /**
   * Retorna los datos maestros activos.
   * @param {'minas'|'labores'|'trabajadores'|'equipos'|'desvios'} tipo
   */
  function get(tipo, filtros = {}) {
    if (!_data) return [];
    let items = _data[tipo] || [];

    // Filtrar labores por mina actual
    if (tipo === 'labores' && filtros.mina) {
      items = items.filter(l =>
        l.mina.toLowerCase() === filtros.mina.toLowerCase()
      );
    }
    // Filtrar trabajadores por guardia actual
    if (tipo === 'trabajadores' && filtros.guardia) {
      items = items.filter(t =>
        !t.guardia || t.guardia === filtros.guardia
      );
    }
    return items;
  }

  /**
   * Puebla todos los <select> del HTML con los datos maestros.
   * Se llama automáticamente en init() y al actualizar datos.
   * También llamar desde app.js cuando cambie la mina o guardia seleccionada.
   */
  function poblarSelects() {
    if (!_data) return;

    const unidadActual  = document.querySelector('[name="unidad"]')?.value  || '';
    const minaActual    = document.querySelector('[name="mina"]')?.value    || '';
    const guardiaActual = document.querySelector('[name="guardia"]')?.value  || '';

    // Unidades (siempre todas)
    const unidades = _data.unidades || [];
    const dlUnidad = document.getElementById('dl-unidad');
    if (dlUnidad) {
      dlUnidad.innerHTML = unidades.map(u => `<option value="${u.nombre}">`).join('');
    }

    // Minas (filtradas por unidad seleccionada)
    const minasFiltradas = unidadActual
      ? _data.minas.filter(m => m.unidad.toLowerCase() === unidadActual.toLowerCase())
      : _data.minas;
    const dlMina = document.getElementById('dl-mina');
    if (dlMina) {
      dlMina.innerHTML = minasFiltradas.map(m => `<option value="${m.nombre}">`).join('');
    }

    // Labores (filtradas por mina seleccionada)
    const laboresFiltradas = minaActual
      ? _data.labores.filter(l => l.mina.toLowerCase() === minaActual.toLowerCase())
      : _data.labores;
    document.querySelectorAll('.laborSelect').forEach(sel =>
      _llenarSelect(sel, laboresFiltradas, l => ({ value: l.nombre, label: `${l.nivel} — ${l.nombre}` }))
    );

    // Trabajadores (filtrados por guardia seleccionada)
    const trabajadoresFiltrados = guardiaActual
      ? _data.trabajadores.filter(t => !t.guardia || t.guardia === guardiaActual)
      : _data.trabajadores;
    document.querySelectorAll('.trabajadorSelect').forEach(sel =>
      _llenarSelect(sel, trabajadoresFiltrados, t => ({ value: t.nombre, label: `${t.nombre} (${t.cargo})` }))
    );

    // Equipos
    document.querySelectorAll('.equipoSelect').forEach(sel =>
      _llenarSelect(sel, _data.equipos, e => ({ value: e.nombre, label: `${e.nombre} — ${e.tipo}` }))
    );

    // Desvíos
    document.querySelectorAll('.desvioSelect').forEach(sel =>
      _llenarSelect(sel, _data.desvios, d => ({ value: d.nombre, label: d.nombre }))
    );

    console.log('[Maestros] Selects poblados:', {
      minas: _data.minas.length,
      labores: laboresFiltradas.length,
      trabajadores: trabajadoresFiltrados.length,
      equipos: _data.equipos.length,
      desvios: _data.desvios.length,
    });
  }

  function _poblarSelect(selector, items, mapFn) {
    document.querySelectorAll(selector).forEach(sel => _llenarSelect(sel, items, mapFn));
  }

  function _llenarSelect(el, items, mapFn) {
    if (!el || !items) return;

    // Input + datalist: permite seleccionar O escribir libremente
    if (el.tagName === 'INPUT' && el.list) {
      el.list.innerHTML = items.map(item => {
        const { value, label } = mapFn(item);
        const extra = label !== value ? label : '';
        return `<option value="${value}">${extra}</option>`;
      }).join('');
      return;
    }

    // Select clásico (campos que sí son listas cerradas)
    const valorActual = el.value;
    el.innerHTML = '';
    items.forEach(item => {
      const { value, label } = mapFn(item);
      const opt = document.createElement('option');
      opt.value = value; opt.textContent = label;
      el.appendChild(opt);
    });
    if (valorActual && [...el.options].some(o => o.value === valorActual)) {
      el.value = valorActual;
    }
  }

  function _toast(msg) {
    const el = document.getElementById('toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    setTimeout(() => el.classList.remove('show'), 3000);
  }

  /**
   * Registrar el Service Worker.
   * Llamar al final del DOMContentLoaded en app.js.
   */
  async function registrarServiceWorker() {
    if (!('serviceWorker' in navigator)) {
      console.warn('[Maestros] Service Workers no soportado en este navegador.');
      return;
    }
    try {
      const reg = await navigator.serviceWorker.register('/service-worker.js', { scope: '/' });
      console.log('[Maestros] Service Worker registrado:', reg.scope);

      // Solicitar Background Sync si está disponible
      if ('sync' in reg) {
        await reg.sync.register('rdm-records-upload');
        console.log('[Maestros] Background Sync registrado.');
      }
    } catch (err) {
      console.warn('[Maestros] Error al registrar Service Worker:', err.message);
    }
  }

  /**
   * Encolar un registro para Background Sync.
   * Guardar en IndexedDB y pedir sync al service worker.
   * Llamar desde app.js cada vez que se agrega un registro nuevo.
   *
   * @param {string} modulo 'avances'|'produccion'|'tareo'|'seguridad'|'equipos'|'relevo'|'cabeceras'
   * @param {Object} record Datos del formulario
   */
  async function encolarRegistro(modulo, record) {
    const localId = `${modulo}_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    const entry   = { ...record, _localId: localId, _syncStatus: 'pendiente', _ts: Date.now() };

    await idbPut(`rdm_${modulo}`, localId, entry);

    // Intentar sync inmediato si hay WiFi
    if (navigator.onLine && window.graphSync?.isAuthenticated()) {
      try {
        await window.graphSync.syncPending();
      } catch {
        // Silencioso — el background sync lo reintentará
      }
    } else {
      // Registrar tag de background sync para cuando vuelva el WiFi
      const swReg = await navigator.serviceWorker?.ready;
      await swReg?.sync?.register('rdm-records-upload').catch(() => {});
    }

    return localId;
  }

  /**
   * Obtener todos los registros de un módulo desde IndexedDB.
   * Reemplaza el localStorage.getItem() del app.js original.
   */
  async function obtenerRegistros(modulo) {
    const db = await openDB();
    return new Promise((resolve, reject) => {
      const tx    = db.transaction(`rdm_${modulo}`, 'readonly');
      const store = tx.objectStore(`rdm_${modulo}`);
      const req   = store.getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror   = () => reject(req.error);
    });
  }

  // Exponer la API pública
  return { init, get, poblarSelects, registrarServiceWorker, encolarRegistro, obtenerRegistros, openDB };
})();

// ─── AUTO-INIT ────────────────────────────────────────────────────────────────
// Cuando el DOM esté listo, inicializar maestros y registrar el SW
document.addEventListener('DOMContentLoaded', async () => {
  await Maestros.registrarServiceWorker();
  await Maestros.init();

  // Re-poblar selects de labores cuando el usuario cambie de mina
  document.querySelector('[name="mina"]')?.addEventListener('change', () => {
    Maestros.poblarSelects();
  });

  // Re-poblar selects de trabajadores cuando cambie la guardia
  document.querySelector('[name="guardia"]')?.addEventListener('change', () => {
    Maestros.poblarSelects();
  });
});

// Exponer globalmente para uso en app.js
window.Maestros = Maestros;
