/**
 * sp-connector.js — SharePoint REST API con autenticación por cookie
 * Reporte Diario Mina Julcani — COPSEM
 * =====================================================================
 * NO requiere registro en Azure AD.
 * NO requiere MSAL.
 * Funciona automáticamente cuando el index.html está hospedado en SharePoint
 * porque el navegador ya tiene la sesión abierta de Microsoft 365.
 *
 * ¿CÓMO USAR?
 *   1. Crear sitio SharePoint "JulcaniMina"
 *   2. Subir todos los archivos de la app a la biblioteca "Documentos"
 *   3. Crear las listas (ver sección LISTAS MÁS ABAJO)
 *   4. Abrir index.html desde SharePoint → listo, sin más configuración
 *
 * LISTAS A CREAR EN SHAREPOINT (una sola vez):
 *   Ir a tu sitio SharePoint → Nueva → Lista → Crear en blanco
 *
 *   RDM_Cabeceras  → columnas: Mina(texto), Fecha(fecha), Turno(texto),
 *                    Guardia(texto), JefeGuardia(texto), Supervisor(texto),
 *                    Estado(texto), Observaciones(texto multilínea), LocalID(texto)
 *
 *   RDM_Avances    → columnas: Nivel(texto), Labor(texto), Programa(número),
 *                    Ejecutado(número), TipoVoladura(texto), Material(texto),
 *                    Desvio(texto), Detalle(texto multilínea),
 *                    CabeceraID(texto), LocalID(texto)
 *
 *   RDM_Produccion → columnas: Nivel(texto), Labor(texto), ProgramaTMH(número),
 *                    EjecutadoTMH(número), TipoVoladura(texto), Material(texto),
 *                    Desvio(texto), Detalle(texto multilínea),
 *                    CabeceraID(texto), LocalID(texto)
 *
 *   RDM_Tareo      → columnas: Trabajador(texto), Area(texto),
 *                    Asistencia(texto), HorasExtra(número), Motivo(texto multilínea),
 *                    CabeceraID(texto), LocalID(texto)
 *
 *   RDM_Seguridad  → columnas: Tipo(texto), Severidad(texto), Ubicacion(texto),
 *                    Responsable(texto), Descripcion(texto multilínea),
 *                    AccionCorrectiva(texto multilínea),
 *                    CabeceraID(texto), LocalID(texto)
 *
 *   RDM_Equipos    → columnas: Equipo(texto), Estado(texto),
 *                    HoroInicio(número), HoroFin(número), Motivo(texto multilínea),
 *                    CabeceraID(texto), LocalID(texto)
 *
 *   RDM_Relevo     → columnas: Prioridad(texto), Responsable(texto),
 *                    Pendiente(texto multilínea),
 *                    CabeceraID(texto), LocalID(texto)
 *
 *   RDM_Maestros_Labores      → columnas: Nivel(texto), Mina(texto), Activo(Sí/No)
 *   RDM_Maestros_Trabajadores → columnas: DNI(texto), Cargo(texto), Guardia(texto), Activo(Sí/No)
 *   RDM_Maestros_Equipos      → columnas: Tipo(texto), Activo(Sí/No)
 *   RDM_Maestros_Desvios      → columnas: Activo(Sí/No)
 */

// ─── CONFIGURACIÓN ─────────────────────────────────────────────────────────────
// Solo cambiar si el sitio de SharePoint tiene un nombre diferente.
// Si la app está en https://copsem.sharepoint.com/sites/JulcaniMina/...
// el conector detecta la URL automáticamente.

const SP = (() => {

  // Detectar la URL base del sitio SharePoint desde window.location
  function getSiteUrl() {
    const loc = window.location;
    // Si está en SharePoint: https://tenant.sharepoint.com/sites/NombreSitio/...
    const match = loc.href.match(/^(https:\/\/[^/]+\/sites\/[^/]+)/);
    if (match) return match[1];
    // Fallback manual (cambiar si es necesario)
    return 'https://copsem.sharepoint.com/sites/JulcaniMina';
  }

  const SITE_URL = getSiteUrl();
  let   _digest  = null;   // Request Digest token (necesario para escribir)
  let   _digestExp = 0;    // Expiración del token

  // ── Helpers REST ────────────────────────────────────────────────────────────

  async function getDigest() {
    // El digest dura ~30 min; reusar si sigue vigente
    if (_digest && Date.now() < _digestExp) return _digest;
    const res  = await spFetch(`${SITE_URL}/_api/contextinfo`, { method: 'POST' });
    const data = await res.json();
    _digest    = data.d?.GetContextWebInformation?.FormDigestValue;
    _digestExp = Date.now() + 25 * 60 * 1000;  // refrescar a los 25 min
    return _digest;
  }

  async function spFetch(url, options = {}) {
    const headers = {
      'Accept':       'application/json;odata=verbose',
      'Content-Type': 'application/json;odata=verbose',
      ...options.headers,
    };
    if (options.method && options.method !== 'GET') {
      headers['X-RequestDigest'] = await getDigest();
    }
    const res = await fetch(url, {
      credentials: 'include',   // ← la clave: usa la cookie de sesión M365
      ...options,
      headers,
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(`SP ${res.status}: ${err.error?.message?.value || res.statusText}`);
    }
    return res;
  }

  async function getListItems(listName, filter = '') {
    let url = `${SITE_URL}/_api/web/lists/getbytitle('${listName}')/items?$top=2000`;
    if (filter) url += `&$filter=${encodeURIComponent(filter)}`;
    const items = [];
    while (url) {
      const res  = await spFetch(url);
      const data = await res.json();
      items.push(...(data.d?.results || []));
      url = data.d?.__next || null;   // paginación
    }
    return items;
  }

  async function createItem(listName, fields) {
    const body = JSON.stringify({
      __metadata: { type: await getListItemType(listName) },
      ...fields,
    });
    const res  = await spFetch(`${SITE_URL}/_api/web/lists/getbytitle('${listName}')/items`, {
      method: 'POST',
      body,
    });
    const data = await res.json();
    return data.d;
  }

  async function updateItem(listName, itemId, fields) {
    const body = JSON.stringify({
      __metadata: { type: await getListItemType(listName) },
      ...fields,
    });
    await spFetch(`${SITE_URL}/_api/web/lists/getbytitle('${listName}')/items(${itemId})`, {
      method:  'POST',
      headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
      body,
    });
  }

  // Caché del tipo de metadata por lista (evita una llamada extra por cada write)
  const _typeCache = {};
  async function getListItemType(listName) {
    if (_typeCache[listName]) return _typeCache[listName];
    const res  = await spFetch(`${SITE_URL}/_api/web/lists/getbytitle('${listName}')?$select=ListItemEntityTypeFullName`);
    const data = await res.json();
    _typeCache[listName] = data.d?.ListItemEntityTypeFullName;
    return _typeCache[listName];
  }

  // ── Sincronización de registros ─────────────────────────────────────────────

  const MODULO_LISTA = {
    cabeceras:  'RDM_Cabeceras',
    avances:    'RDM_Avances',
    produccion: 'RDM_Produccion',
    tareo:      'RDM_Tareo',
    seguridad:  'RDM_Seguridad',
    equipos:    'RDM_Equipos',
    relevo:     'RDM_Relevo',
  };

  const MAPPERS = {
    cabeceras:  r => ({ Title: r.unidad + '-' + r.fecha + '-' + r.turno + '-' + r.guardia,
                        Mina: r.mina, Fecha: r.fecha, Turno: r.turno, Guardia: r.guardia,
                        JefeGuardia: r.jefe, Supervisor: r.supervisor || '',
                        Estado: r.estado || 'Borrador', Observaciones: r.observaciones || '',
                        LocalID: r._localId }),
    avances:    r => ({ Title: 'AV-' + r._localId, Nivel: r.nivel, Labor: r.labor,
                        Programa: +r.programa || 0, Ejecutado: +r.ejecutado || 0,
                        TipoVoladura: r.tipo, Material: r.material, Desvio: r.desvio,
                        Detalle: r.detalle || '', CabeceraID: r.cabeceraId || '',
                        LocalID: r._localId }),
    produccion: r => ({ Title: 'PR-' + r._localId, Nivel: r.nivel, Labor: r.labor,
                        ProgramaTMH: +r.programa || 0, EjecutadoTMH: +r.ejecutado || 0,
                        TipoVoladura: r.tipo, Material: r.material, Desvio: r.desvio,
                        Detalle: r.detalle || '', CabeceraID: r.cabeceraId || '',
                        LocalID: r._localId }),
    tareo:      r => ({ Title: 'TA-' + r._localId, Trabajador: r.trabajador, Area: r.area,
                        Asistencia: r.asistencia, HorasExtra: +r.horasExtra || 0,
                        Motivo: r.motivo || '', CabeceraID: r.cabeceraId || '',
                        LocalID: r._localId }),
    seguridad:  r => ({ Title: 'SE-' + r._localId, Tipo: r.tipo, Severidad: r.severidad,
                        Ubicacion: r.ubicacion, Responsable: r.responsable || '',
                        Descripcion: r.descripcion, AccionCorrectiva: r.accion || '',
                        CabeceraID: r.cabeceraId || '', LocalID: r._localId }),
    equipos:    r => ({ Title: 'EQ-' + r._localId, Equipo: r.equipo, EstadoEquipo: r.estado,
                        HoroInicio: +r.inicio || 0, HoroFin: +r.fin || 0,
                        Motivo: r.motivo || '', CabeceraID: r.cabeceraId || '',
                        LocalID: r._localId }),
    relevo:     r => ({ Title: 'RE-' + r._localId, Prioridad: r.prioridad,
                        Responsable: r.responsable || '', Pendiente: r.pendiente,
                        CabeceraID: r.cabeceraId || '', LocalID: r._localId }),
  };

  /**
   * Subir todos los registros pendientes de IndexedDB a SharePoint.
   * @param {Function} onProgress (modulo, total, hecho) — callback para UI
   */
  async function syncPending(onProgress) {
    const result = { synced: 0, failed: 0, errors: [] };

    for (const [modulo, listName] of Object.entries(MODULO_LISTA)) {
      const pending = await _getPending(modulo);
      if (!pending.length) continue;

      for (let i = 0; i < pending.length; i++) {
        if (onProgress) onProgress(modulo, pending.length, i);
        const record = pending[i];
        try {
          const fields = MAPPERS[modulo](record);

          // Buscar si ya existe en SharePoint por LocalID
          const existing = await getListItems(listName, `LocalID eq '${record._localId}'`);
          if (existing.length > 0) {
            await updateItem(listName, existing[0].Id, fields);
          } else {
            const created = await createItem(listName, fields);
            // Guardar el ID de SharePoint en IndexedDB para actualizaciones futuras
            await _markSynced(modulo, record._localId, created.Id);
          }
          await _markSynced(modulo, record._localId);
          result.synced++;
        } catch (err) {
          result.failed++;
          result.errors.push(`${modulo}[${record._localId}]: ${err.message}`);
          console.error('[SP] Error sync:', err);
        }
      }
    }
    return result;
  }

  /**
   * Cambiar el Estado de una cabecera a "EnRevision".
   * Power Automate o un Flow de SharePoint puede detectar este cambio
   * y notificar al supervisor en Teams.
   */
  async function sendToReview(spItemId) {
    await updateItem('RDM_Cabeceras', spItemId, { Estado: 'EnRevision' });
  }

  // ── Datos maestros desde SharePoint ─────────────────────────────────────────

  /**
   * Cargar datos maestros (labores, trabajadores, equipos, desvíos) desde SharePoint.
   * Si falla (offline), retorna null y maestros.js usa el caché de IndexedDB.
   */
  async function fetchMaestros() {
    const [labores, trabajadores, equipos, desvios] = await Promise.all([
      getListItems('RDM_Maestros_Labores',      'Activo eq 1').catch(() => null),
      getListItems('RDM_Maestros_Trabajadores', 'Activo eq 1').catch(() => null),
      getListItems('RDM_Maestros_Equipos',      'Activo eq 1').catch(() => null),
      getListItems('RDM_Maestros_Desvios',      'Activo eq 1').catch(() => null),
    ]);

    // Si alguna lista no existe aún, retornar null (usará datos de emergencia)
    if (!labores || !trabajadores || !equipos || !desvios) return null;

    return {
      minas: [
        { id: 'acchilla', nombre: 'Acchilla', unidad: 'Julcani' },
        { id: 'estela',   nombre: 'Estela',   unidad: 'Julcani' },
      ],
      labores: labores.map(i => ({
        id: String(i.Id), nombre: i.Title, nivel: i.Nivel || '', mina: i.Mina || '',
      })),
      trabajadores: trabajadores.map(i => ({
        id: String(i.Id), nombre: i.Title, dni: i.DNI || '',
        cargo: i.Cargo || '', guardia: i.Guardia || '',
      })),
      equipos: equipos.map(i => ({
        id: String(i.Id), nombre: i.Title, tipo: i.Tipo || '',
      })),
      desvios: desvios.map(i => ({
        id: String(i.Id), nombre: i.Title,
      })),
    };
  }

  // ── Alertas directas (sin Power Automate) ───────────────────────────────────

  /**
   * Enviar alerta a Teams via Incoming Webhook (gratis, sin Power Automate).
   * Configurar el webhook en Teams: Canal → ... → Conectores → Incoming Webhook.
   * Pegar la URL del webhook en TEAMS_WEBHOOK_URL.
   */
  const TEAMS_WEBHOOK_URL = 'PEGAR_URL_WEBHOOK_TEAMS_AQUI';

  async function alertTeams(titulo, mensaje, color = '174a4f') {
    if (!TEAMS_WEBHOOK_URL || TEAMS_WEBHOOK_URL.includes('PEGAR')) return;
    try {
      await fetch(TEAMS_WEBHOOK_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          '@type':    'MessageCard',
          '@context': 'https://schema.org/extensions',
          themeColor: color,
          summary:    titulo,
          sections: [{ activityTitle: titulo, activityText: mensaje }],
        }),
      });
    } catch (e) {
      console.warn('[SP] Teams webhook error:', e.message);
    }
  }

  /**
   * Enviar alerta a WhatsApp via Meta Cloud API (gratis hasta 1000 mensajes/mes).
   * Requiere cuenta de WhatsApp Business en Meta for Developers.
   */
  const WHATSAPP_CONFIG = {
    TOKEN:    'PEGAR_TOKEN_META_AQUI',
    PHONE_ID: 'PEGAR_PHONE_NUMBER_ID_AQUI',
    TO:       'NUMERO_SUPERVISOR_CON_CODIGO_PAIS',  // ej: 51987654321
  };

  async function alertWhatsApp(mensaje) {
    if (!WHATSAPP_CONFIG.TOKEN || WHATSAPP_CONFIG.TOKEN.includes('PEGAR')) return;
    try {
      await fetch(`https://graph.facebook.com/v19.0/${WHATSAPP_CONFIG.PHONE_ID}/messages`, {
        method:  'POST',
        headers: {
          'Authorization': `Bearer ${WHATSAPP_CONFIG.TOKEN}`,
          'Content-Type':  'application/json',
        },
        body: JSON.stringify({
          messaging_product: 'whatsapp',
          to:   WHATSAPP_CONFIG.TO,
          type: 'text',
          text: { body: mensaje },
        }),
      });
    } catch (e) {
      console.warn('[SP] WhatsApp error:', e.message);
    }
  }

  // ── IndexedDB helpers ────────────────────────────────────────────────────────

  async function _getDB() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open('rdm_julcani', 1);
      req.onupgradeneeded = e => {
        const db = e.target.result;
        ['cabeceras','avances','produccion','tareo','seguridad','equipos','relevo'].forEach(m => {
          if (!db.objectStoreNames.contains(`rdm_${m}`)) {
            const s = db.createObjectStore(`rdm_${m}`, { keyPath: '_localId' });
            s.createIndex('syncStatus', '_syncStatus');
          }
        });
        if (!db.objectStoreNames.contains('maestros')) db.createObjectStore('maestros');
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror   = () => reject(req.error);
    });
  }

  async function _getPending(modulo) {
    const db = await _getDB();
    return new Promise((resolve, reject) => {
      const tx  = db.transaction(`rdm_${modulo}`, 'readonly');
      const idx = tx.objectStore(`rdm_${modulo}`).index('syncStatus');
      const req = idx.getAll(IDBKeyRange.only('pendiente'));
      req.onsuccess = () => resolve(req.result || []);
      req.onerror   = () => reject(req.error);
    });
  }

  async function _markSynced(modulo, localId, spId = null) {
    const db = await _getDB();
    return new Promise((resolve, reject) => {
      const tx    = db.transaction(`rdm_${modulo}`, 'readwrite');
      const store = tx.objectStore(`rdm_${modulo}`);
      const req   = store.get(localId);
      req.onsuccess = () => {
        const record = req.result;
        if (!record) return resolve();
        record._syncStatus = 'synced';
        record._syncedAt   = new Date().toISOString();
        if (spId) record._spId = spId;
        store.put(record);
        tx.oncomplete = resolve;
        tx.onerror    = () => reject(tx.error);
      };
    });
  }

  // ── API pública ──────────────────────────────────────────────────────────────

  return {
    SITE_URL,
    syncPending,
    sendToReview,
    fetchMaestros,
    alertTeams,
    alertWhatsApp,
    getListItems,
    createItem,
    updateItem,
    isAvailable: () => window.location.hostname.includes('sharepoint.com'),
  };

})();

// Exponer globalmente
window.SP = SP;

// Al volver a tener conexión, intentar sincronizar pendientes automáticamente
window.addEventListener('online', async () => {
  if (!SP.isAvailable()) return;
  console.log('[SP] WiFi detectado — sincronizando pendientes...');
  try {
    const result = await SP.syncPending();
    if (result.synced > 0) {
      console.log(`[SP] Auto-sync: ${result.synced} registros subidos.`);
      // Actualizar badge de pendientes si la app lo tiene
      const badge = document.getElementById('pendingBadge');
      if (badge) badge.textContent = `Pendientes: ${result.failed}`;
    }
  } catch (e) {
    console.warn('[SP] Error en auto-sync:', e.message);
  }
});
