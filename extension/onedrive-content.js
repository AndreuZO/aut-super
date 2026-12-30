// Content script de Aut Super para OneDrive / SharePoint (epctech-my.sharepoint.com).
// Lee únicamente los nombres de archivo y la columna "Modificado por" desde el DOM (0 descargas, 0 fetch).
(() => {
  'use strict';

  const DOM = window.AutSuperOneDriveDom;
  if (!DOM || window.__autSuperOneDriveCargado) return;
  window.__autSuperOneDriveCargado = true;

  const PENDING_KEY = 'autSuperPendingScan';
  const PROGRESS_KEY = 'autSuperScanProgress';
  const SCANS_KEY = 'autSuperScans';
  const LAST_SCAN_KEY = 'autSuperLastScan';

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  function h(tag, attrs, ...children) {
    const el = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (k === 'onclick') el.addEventListener('click', v);
        else if (k === 'class') el.className = v;
        else if (k === 'hidden') el.hidden = Boolean(v);
        else if (v != null) el.setAttribute(k, v);
      }
    }
    for (const c of children) {
      if (c != null) el.append(typeof c === 'string' ? document.createTextNode(c) : c);
    }
    return el;
  }

  function logoSvg() {
    const wrap = h('span', { class: 'as-pill-logo' });
    wrap.innerHTML =
      '<svg viewBox="0 0 128 128" aria-hidden="true">' +
      '<linearGradient id="as-g1" x1="38" y1="82" x2="89" y2="46" gradientUnits="userSpaceOnUse">' +
      '<stop offset="0" stop-color="#00E5FF"/><stop offset="1" stop-color="#10B981"/></linearGradient>' +
      '<rect x="2.5" y="2.5" width="123" height="123" rx="26" fill="#0B1930" stroke="#00C7D9" stroke-width="6"/>' +
      '<path d="M38.4 25v78M64 25v78M89.4 25v78" stroke="#E6F4FF" stroke-width="7" stroke-linecap="round"/>' +
      '<path d="M38.4 82 89.4 46" stroke="url(#as-g1)" stroke-width="7"/>' +
      '<circle cx="38.4" cy="82" r="8" fill="#00E5FF"/><circle cx="64" cy="64" r="8" fill="#08CFBF"/><circle cx="89.4" cy="46" r="8" fill="#10B981"/></svg>';
    return wrap;
  }

  /**
   * Obtiene el número de proyecto visible actualmente desde la URL de SharePoint o el título del documento.
   * @returns {string}
   */
  function detectCurrentProjectId() {
    try {
      const u = new URL(location.href);
      const id = u.searchParams.get('id') || '';
      const segs = id.split('/').filter(Boolean);
      const last = segs[segs.length - 1] || '';
      if (/^\d{5,9}$/.test(last)) return last;
    } catch (_) {
      // ignore
    }
    const m = /^(\d{5,9})\b/.exec((document.title || '').trim());
    return m ? m[1] : '';
  }

  async function wakeScanTab() {
    try {
      const res = await chrome.runtime.sendMessage({ type: 'WAKE_SCAN_TAB' });
      return Boolean(res && res.ok);
    } catch (_) {
      return false;
    }
  }

  /**
   * Espera a que aparezcan filas del grid o un mensaje confirmado de carpeta vacía / error.
   * Si la pestaña está oculta y SharePoint tarda en hidratar el grid, despierta la pestaña una vez.
   * @param {number} timeoutMs
   * @param {boolean} [isAuto]
   */
  async function waitForGridReady(timeoutMs = 18000, isAuto = false) {
    const start = Date.now();
    let wokeDuringWait = false;
    while (Date.now() - start < timeoutMs) {
      const rows = DOM.collectVisibleRows(document);
      if (rows.length > 0) return 'ok';
      const elapsed = Date.now() - start;
      const state = DOM.detectFolderState(document);
      if (state === 'not_found' && elapsed > 1200) return 'not_found';
      if (DOM.hasExplicitEmptyMessage(document) && elapsed > 1800) return 'empty';

      // Si Chrome congeló la hidratación inicial de SharePoint en pestaña oculta, despertar brevemente
      if (isAuto && document.hidden && !wokeDuringWait && elapsed > 4500) {
        wokeDuringWait = true;
        await wakeScanTab();
      }

      const scroller = DOM.findScrollContainer(document);
      if (scroller && !DOM.isGridLoadingMore(document, scroller) && elapsed > 6000 && (!document.hidden || !isAuto)) {
        return 'empty';
      }
      await sleep(300);
    }
    return DOM.detectFolderState(document);
  }

  /**
   * Recorre el grid virtualizado de OneDrive ([data-automationid="spgrid"]) de arriba a abajo
   * recolectando todos los archivos y sus responsables sin descargar nada.
   * Soporta carga diferida de SharePoint (lotes de 30 en 30 en carpetas con 100-500+ archivos).
   * @param {(info: { count: number, pct: number, waking?: boolean }) => void} [onProgress]
   * @param {boolean} [isAuto]
   */
  async function scanCurrentFolder(onProgress, isAuto = false) {
    const initialState = await waitForGridReady(18000, isAuto);
    if (initialState !== 'ok') {
      return {
        folderState: initialState,
        items: [],
      };
    }

    return DOM.scanVirtualizedGrid({
      doc: document,
      sleep,
      isAuto,
      onProgress,
      onNeedWake: wakeScanTab,
    });
  }

  // ---------- Interfaz flotante KIPUGIA en OneDrive ----------
  let scanning = false;
  let lastUrl = location.href;
  let ui = null;

  function buildUi() {
    if (ui) return ui;
    const badge = h('span', { class: 'as-pill-badge' }, '');
    const pillText = h('span', {}, 'Control cierre de Proyectos');
    const pill = h('button', { type: 'button', class: 'as-pill', translate: 'no' }, logoSvg(), pillText, badge);

    const toastTitle = h('strong', {}, 'Control cierre de Proyectos — OneDrive');
    const toastSub = h('span', {}, 'Verificando evidencias Grado C y D');
    const toastMsg = h('p', { class: 'as-toast-msg' }, 'Lee nombres y responsables del listado actual sin descargar archivos.');
    const barFill = h('i', {});
    const bar = h('div', { class: 'as-toast-bar' }, barFill);
    const btnScan = h('button', { type: 'button', class: 'as-btn as-btn-primary' }, 'Escanear carpeta');
    const btnOpen = h('button', { type: 'button', class: 'as-btn' }, 'Abrir tablero');
    const btnClose = h('button', { type: 'button', class: 'as-toast-x', title: 'Ocultar' }, '×');

    const toast = h(
      'div',
      { class: 'as-toast', hidden: true, translate: 'no' },
      h('div', { class: 'as-toast-head' }, logoSvg(), h('div', { class: 'as-toast-title' }, toastTitle, toastSub), btnClose),
      h('div', { class: 'as-toast-body' }, toastMsg, bar, h('div', { class: 'as-toast-actions' }, btnScan, btnOpen))
    );

    pill.addEventListener('click', () => {
      toast.hidden = !toast.hidden;
    });
    btnClose.addEventListener('click', () => {
      toast.hidden = true;
    });
    btnScan.addEventListener('click', () => {
      runScan(detectCurrentProjectId(), false);
    });
    btnOpen.addEventListener('click', () => {
      chrome.runtime.sendMessage({ type: 'OPEN_DASHBOARD', projectId: detectCurrentProjectId() });
    });

    const dock = h('div', { class: 'as-dock', translate: 'no' }, toast, pill);
    document.body.append(dock);

    ui = { dock, pill, pillText, badge, toast, toastTitle, toastSub, toastMsg, barFill, btnScan, btnOpen };
    refreshBadge();
    return ui;
  }

  function refreshBadge() {
    if (!ui || scanning) return;
    const proj = detectCurrentProjectId();
    ui.pill.classList.remove('as-ok', 'as-warn', 'as-busy');
    if (proj) {
      ui.badge.textContent = proj;
      ui.badge.hidden = false;
      ui.toastSub.textContent = `Carpeta proyecto ${proj}`;
      ui.btnScan.textContent = `Escanear ${proj}`;
    } else {
      ui.badge.textContent = 'Raíz';
      ui.badge.hidden = false;
      ui.toastSub.textContent = 'FOTOS DE AUDITORIA';
      ui.btnScan.textContent = 'Escanear vista actual';
    }
  }

  async function saveScanResult(projectKey, payload) {
    const data = await chrome.storage.local.get([SCANS_KEY]);
    const scans = (data && data[SCANS_KEY]) || {};
    scans[projectKey] = payload;

    // Mantener máximo 10 proyectos recientes en storage local para mantenerlo ligero y rápido
    const keys = Object.keys(scans);
    if (keys.length > 10) {
      keys
        .sort((a, b) => (scans[b].scannedAt || 0) - (scans[a].scannedAt || 0))
        .slice(10)
        .forEach((k) => delete scans[k]);
    }

    await chrome.storage.local.set({
      [SCANS_KEY]: scans,
      [LAST_SCAN_KEY]: payload,
    });
  }

  /**
   * Ejecuta el escaneo del listado visible (con auto-scroll) y guarda el resultado en chrome.storage.local.
   * @param {string} targetProject
   * @param {boolean} isAuto
   */
  async function runScan(targetProject, isAuto) {
    if (scanning) return;
    scanning = true;
    const proj = targetProject || detectCurrentProjectId() || 'CARPETA';
    buildUi();

    ui.toast.hidden = false;
    ui.pill.classList.remove('as-ok', 'as-warn');
    ui.pill.classList.add('as-busy');
    ui.btnScan.disabled = true;
    ui.pillText.textContent = 'Escaneando…';
    ui.badge.textContent = proj;
    ui.toastSub.textContent = isAuto ? `Verificación automática · ${proj}` : `Escaneando ${proj}…`;
    ui.toastMsg.textContent = isAuto
      ? 'Leyendo listado completo de OneDrive… volverá al tablero y cerrará esta pestaña al terminar.'
      : 'Recorriendo listado de OneDrive sin descargar archivos…';
    ui.barFill.style.width = '12%';

    try {
      if (isAuto) {
        chrome.storage.local.set({
          [PROGRESS_KEY]: { projectId: proj, phase: 'scanning', count: 0, pct: 25, updatedAt: Date.now() },
        }).catch(() => {});
      }

      let lastPush = 0;
      const result = await scanCurrentFolder(({ count, pct, waking }) => {
        ui.barFill.style.width = `${Math.max(12, pct)}%`;
        if (waking) {
          ui.toastMsg.textContent = 'Carpeta grande (+30 archivos): leyendo todos los lotes… volverá al tablero automáticamente.';
          if (isAuto) {
            lastPush = Date.now();
            chrome.storage.local.set({
              [PROGRESS_KEY]: {
                projectId: proj,
                phase: 'waking',
                count,
                pct: Math.max(25, Math.min(96, pct)),
                updatedAt: lastPush,
              },
            }).catch(() => {});
          }
          return;
        }
        ui.toastMsg.textContent = isAuto
          ? `Leyendo archivos… (${count} detectados). Al terminar volverá al tablero automáticamente.`
          : `Leyendo nombres y responsables… (${count} elementos detectados)`;
        if (isAuto && Date.now() - lastPush > 250) {
          lastPush = Date.now();
          chrome.storage.local.set({
            [PROGRESS_KEY]: {
              projectId: proj,
              phase: 'scanning',
              count,
              pct: Math.max(25, Math.min(96, pct)),
              updatedAt: lastPush,
            },
          }).catch(() => {});
        }
      }, isAuto);

      const payload = {
        projectId: proj,
        folderUrl: location.href,
        folderTitle: document.title,
        folderState: result.folderState,
        scannedAt: Date.now(),
        items: result.items,
      };

      await saveScanResult(proj, payload);

      if (isAuto) {
        // Avisar al service worker para cerrar la pestaña temporal y devolver el foco al tablero
        chrome.runtime.sendMessage({ type: 'SCAN_COMPLETE', projectId: proj }).catch(() => {});
      } else {
        await chrome.storage.local.remove([PENDING_KEY, PROGRESS_KEY]);
      }

      ui.barFill.style.width = '100%';
      ui.pill.classList.remove('as-busy');
      if (result.folderState === 'not_found') {
        ui.pill.classList.add('as-warn');
        ui.pillText.textContent = 'Carpeta no hallada';
        ui.toastMsg.textContent = `No se encontró la carpeta ${proj} en OneDrive. Se notificó al tablero.`;
      } else if (result.folderState === 'empty') {
        ui.pill.classList.add('as-warn');
        ui.pillText.textContent = '0 archivos';
        ui.toastMsg.textContent = `La carpeta ${proj} está vacía. Resultado enviado al tablero.`;
      } else {
        ui.pill.classList.add('as-ok');
        ui.pillText.textContent = `Listo · ${result.items.length}`;
        ui.toastMsg.textContent = `✓ ${result.items.length} elementos leídos y enviados al tablero (sin descargas).`;
      }
    } catch (err) {
      const errMsg = err && err.message ? err.message : String(err);
      ui.pill.classList.remove('as-busy');
      ui.pill.classList.add('as-warn');
      ui.pillText.textContent = 'Error al leer';
      ui.toastMsg.textContent = `No se pudo completar la lectura: ${errMsg}`;
      if (isAuto) {
        await chrome.storage.local.set({
          [PROGRESS_KEY]: {
            projectId: proj,
            phase: 'error',
            error: errMsg,
            count: 0,
            pct: 0,
            updatedAt: Date.now(),
          },
        }).catch(() => {});
        chrome.runtime.sendMessage({ type: 'SCAN_COMPLETE', projectId: proj }).catch(() => {});
      }
    } finally {
      ui.btnScan.disabled = false;
      scanning = false;
    }
  }

  /**
   * Comprueba si ESTA pestaña exacta fue abierta por el tablero para escanear un proyecto.
   * En las pestañas normales de OneDrive que abre el usuario, no se muestra ningún botón flotante.
   */
  async function checkPendingScan() {
    if (scanning) return;
    try {
      const res = await chrome.runtime.sendMessage({ type: 'CHECK_ONEDRIVE_JOB' });
      if (res && res.active && res.projectId) {
        await runScan(res.projectId, true);
      }
    } catch (_) {
      // Uso manual normal de OneDrive: no mostrar nada
    }
  }

  checkPendingScan();

  // Si la pestaña asignada terminó login SSO y aterrizó en la carpeta por SPA, retomar el escaneo
  setInterval(() => {
    if (document.hidden || scanning) return;
    if (location.href !== lastUrl) {
      lastUrl = location.href;
      if (ui) refreshBadge();
      checkPendingScan();
    }
  }, 900);
})();
