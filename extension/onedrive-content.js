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
  const PENDING_TTL_MS = 3 * 60 * 1000;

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

  /**
   * Espera a que aparezcan filas del grid o un mensaje confirmado de carpeta vacía / error.
   * @param {number} timeoutMs
   */
  async function waitForGridReady(timeoutMs = 18000) {
    const start = Date.now();
    while (Date.now() - start < timeoutMs) {
      const rows = DOM.collectVisibleRows(document);
      if (rows.length > 0) return 'ok';
      const elapsed = Date.now() - start;
      const state = DOM.detectFolderState(document);
      const hasGrid = Boolean(DOM.findScrollContainer(document));
      if (state === 'not_found' && elapsed > 1200) return 'not_found';
      if (hasGrid && state === 'empty' && elapsed > 3000) return 'empty';
      await sleep(300);
    }
    return DOM.detectFolderState(document);
  }

  /**
   * Recorre el grid virtualizado de OneDrive ([data-automationid="spgrid"]) de arriba a abajo
   * recolectando todos los archivos y sus responsables sin descargar nada.
   * Soporta carga diferida de SharePoint (lotes de 30 en 30 en carpetas con 100+ archivos).
   * @param {(info: { count: number, pct: number }) => void} [onProgress]
   */
  async function scanCurrentFolder(onProgress) {
    const initialState = await waitForGridReady(18000);
    if (initialState !== 'ok') {
      return {
        folderState: initialState,
        items: [],
      };
    }

    const collected = new Map();
    const harvest = () => {
      const before = collected.size;
      for (const row of DOM.collectVisibleRows(document)) {
        const prev = collected.get(row.rowId);
        // Si antes faltaba el uploader y ahora aparece, lo actualizamos
        if (!prev || (!prev.uploader && row.uploader)) {
          collected.set(row.rowId, row);
        }
      }
      return collected.size - before;
    };

    const scroller = DOM.findScrollContainer(document);
    if (!scroller || scroller.scrollHeight <= scroller.clientHeight + 8) {
      harvest();
      await sleep(350);
      harvest();
      if (onProgress) onProgress({ count: collected.size, pct: 100 });
      return { folderState: 'ok', items: [...collected.values()] };
    }

    const originalTop = scroller.scrollTop;
    scroller.scrollTop = 0;
    await sleep(220);
    harvest();

    const maxSteps = 320;
    let bottomStablePasses = 0;
    let lastScrollHeight = scroller.scrollHeight;

    for (let step = 0; step < maxSteps; step++) {
      const curScrollHeight = scroller.scrollHeight;
      if (curScrollHeight > lastScrollHeight + 4) {
        lastScrollHeight = curScrollHeight;
        bottomStablePasses = 0;
      }

      const maxTop = Math.max(0, curScrollHeight - scroller.clientHeight);
      const pct = maxTop > 0 ? Math.min(96, Math.round((scroller.scrollTop / maxTop) * 100)) : 100;
      if (onProgress) onProgress({ count: collected.size, pct });

      if (scroller.scrollTop >= maxTop - 2) {
        const added = harvest();
        const isLoadingMore = Boolean(document.querySelector('.ms-Spinner, [role="progressbar"]'));
        if (added > 0 || isLoadingMore || scroller.scrollHeight > curScrollHeight + 4) {
          bottomStablePasses = 0;
        } else {
          bottomStablePasses++;
        }
        // Esperar 4 pasadas estables (~1.8s) para permitir que SharePoint cargue el siguiente lote de 30 archivos
        if (bottomStablePasses >= 4) break;
        await sleep(450);
        continue;
      }

      const jump = Math.max(220, Math.floor((scroller.clientHeight || 400) * 0.72));
      scroller.scrollTop = Math.min(maxTop, scroller.scrollTop + jump);
      await sleep(200);
      harvest();
    }

    // Restaurar scroll al inicio para dejar la vista prolija al supervisor
    scroller.scrollTop = originalTop;
    if (onProgress) onProgress({ count: collected.size, pct: 100 });

    return {
      folderState: collected.size > 0 ? 'ok' : 'empty',
      items: [...collected.values()],
    };
  }

  // ---------- Interfaz flotante KIPUGIA en OneDrive ----------
  let scanning = false;
  let lastUrl = location.href;
  let ui = null;

  function buildUi() {
    const badge = h('span', { class: 'as-pill-badge' }, '');
    const pillText = h('span', {}, 'Aut Super');
    const pill = h('button', { type: 'button', class: 'as-pill', translate: 'no' }, logoSvg(), pillText, badge);

    const toastTitle = h('strong', {}, 'Aut Super — OneDrive');
    const toastSub = h('span', {}, 'Listo para verificar evidencias');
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

    // Mantener máximo 25 proyectos recientes en storage local
    const keys = Object.keys(scans);
    if (keys.length > 25) {
      keys
        .sort((a, b) => (scans[b].scannedAt || 0) - (scans[a].scannedAt || 0))
        .slice(25)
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

    ui.toast.hidden = false;
    ui.pill.classList.remove('as-ok', 'as-warn');
    ui.pill.classList.add('as-busy');
    ui.btnScan.disabled = true;
    ui.pillText.textContent = 'Escaneando…';
    ui.badge.textContent = proj;
    ui.toastSub.textContent = isAuto ? `Verificación automática · ${proj}` : `Escaneando ${proj}…`;
    ui.toastMsg.textContent = 'Recorriendo listado de OneDrive sin descargar archivos…';
    ui.barFill.style.width = '12%';

    try {
      if (isAuto) {
        chrome.storage.local.set({
          [PROGRESS_KEY]: { projectId: proj, phase: 'scanning', count: 0, pct: 25, updatedAt: Date.now() },
        }).catch(() => {});
      }

      let lastPush = 0;
      const result = await scanCurrentFolder(({ count, pct }) => {
        ui.barFill.style.width = `${Math.max(12, pct)}%`;
        ui.toastMsg.textContent = `Leyendo nombres y responsables… (${count} elementos detectados)`;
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
      });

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
        // Avisar al service worker para cerrar la pestaña silenciosa en segundo plano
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
        ui.toastMsg.textContent = `✓ ${result.items.length} elementos leídos y enviados a Aut Super (sin descargas).`;
      }
    } catch (err) {
      ui.pill.classList.remove('as-busy');
      ui.pill.classList.add('as-warn');
      ui.pillText.textContent = 'Error al leer';
      ui.toastMsg.textContent = `No se pudo completar la lectura: ${err && err.message ? err.message : err}`;
    } finally {
      ui.btnScan.disabled = false;
      scanning = false;
    }
  }

  /**
   * Comprueba si el tablero solicitó una verificación automática para la carpeta abierta.
   */
  async function checkPendingScan() {
    if (scanning) return;
    const data = await chrome.storage.local.get([PENDING_KEY]);
    const pending = data && data[PENDING_KEY];
    if (!pending || !pending.projectId) return;
    if (Date.now() - (pending.requestedAt || 0) > PENDING_TTL_MS) {
      await chrome.storage.local.remove(PENDING_KEY);
      return;
    }

    const currentProj = detectCurrentProjectId();
    // Si estamos en la carpeta solicitada (o SharePoint mostró error/404 para esa URL con id=.../<projectId>)
    const urlMentionsProject = location.href.includes(pending.projectId);
    if (currentProj === pending.projectId || urlMentionsProject) {
      await runScan(pending.projectId, true);
    }
  }

  buildUi();
  checkPendingScan();

  // Escuchar cambios de URL SPA dentro de SharePoint y nuevas solicitudes desde el tablero
  setInterval(() => {
    if (location.href !== lastUrl) {
      lastUrl = location.href;
      refreshBadge();
      checkPendingScan();
    }
  }, 800);

  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === 'local' && changes[PENDING_KEY] && changes[PENDING_KEY].newValue) {
      checkPendingScan();
    }
  });
})();
