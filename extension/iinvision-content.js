// Content script de Aut Super para iinvision (iinvision.epcglobalsolutions.com).
// 1. Muestra la píldora flotante discreta KIPUGIA para abrir el tablero en cualquier momento.
// 2. Cuando Aut Super inicia una "Revisión automática de proyecto", busca el proyecto en /Item,
//    marca el check "Seleccionar todo", abre el menú contextual -> Excel y captura el .xlsx en memoria
//    sin descargar archivos redundantes ni hacer llamadas de red.
(() => {
  'use strict';
  if (window.__autSuperIinvisionCargado) return;
  window.__autSuperIinvisionCargado = true;

  const DOM = window.AutSuperIinvisionDom;
  const PROGRESS_KEY = 'autSuperIinvisionProgress';
  const RESULT_KEY = 'autSuperIinvisionResult';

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
      '<linearGradient id="as-gi" x1="38" y1="82" x2="89" y2="46" gradientUnits="userSpaceOnUse">' +
      '<stop offset="0" stop-color="#00E5FF"/><stop offset="1" stop-color="#10B981"/></linearGradient>' +
      '<rect x="2.5" y="2.5" width="123" height="123" rx="26" fill="#0B1930" stroke="#00C7D9" stroke-width="6"/>' +
      '<path d="M38.4 25v78M64 25v78M89.4 25v78" stroke="#E6F4FF" stroke-width="7" stroke-linecap="round"/>' +
      '<path d="M38.4 82 89.4 46" stroke="url(#as-gi)" stroke-width="7"/>' +
      '<circle cx="38.4" cy="82" r="8" fill="#00E5FF"/><circle cx="64" cy="64" r="8" fill="#08CFBF"/><circle cx="89.4" cy="46" r="8" fill="#10B981"/></svg>';
    return wrap;
  }

  // ---------- Píldora + Toast KIPUGIA (solo se muestra cuando está analizando) ----------
  let ui = null;
  let running = false;
  let cancelled = false;
  let activeToken = '';

  function ensureUi() {
    if (ui) return ui;
    const pillText = h('span', {}, 'Control cierre de Proyectos');
    const pillBadge = h('span', { class: 'as-pill-badge' }, 'iinvision');
    const pill = h(
      'button',
      {
        type: 'button',
        class: 'as-pill',
        title: 'Control cierre de Proyectos — Extrayendo proyecto desde iinvision',
      },
      logoSvg(),
      pillText,
      pillBadge
    );

    const toastTitle = h('strong', {}, 'Control cierre de Proyectos — iinvision');
    const toastSub = h('span', {}, 'Extracción automática');
    const toastMsg = h('p', { class: 'as-toast-msg' }, 'Preparando búsqueda del proyecto…');
    const barFill = h('i', {});
    const bar = h('div', { class: 'as-toast-bar' }, barFill);
    const btnCancel = h('button', { type: 'button', class: 'as-btn' }, 'Cancelar');
    const btnCloseToast = h('button', { type: 'button', class: 'as-toast-x', title: 'Ocultar' }, '×');

    const toast = h(
      'div',
      { class: 'as-toast', hidden: true, translate: 'no' },
      h('div', { class: 'as-toast-head' }, logoSvg(), h('div', { class: 'as-toast-title' }, toastTitle, toastSub), btnCloseToast),
      h('div', { class: 'as-toast-body' }, toastMsg, bar, h('div', { class: 'as-toast-actions' }, btnCancel))
    );

    const dock = h('div', { class: 'as-dock', translate: 'no' }, toast, pill);
    document.body.append(dock);

    pill.addEventListener('click', () => {
      toast.hidden = !toast.hidden;
    });

    btnCloseToast.addEventListener('click', () => {
      toast.hidden = true;
    });

    btnCancel.addEventListener('click', () => {
      cancelled = true;
      disarmBridge(activeToken);
      chrome.runtime.sendMessage({ type: 'CANCEL_IINVISION_REVIEW' });
    });

    ui = { dock, pill, pillText, pillBadge, toast, toastTitle, toastSub, toastMsg, barFill };
    return ui;
  }

  // ---------- Comunicación segura con el puente MAIN (iinvision-export-bridge.js) ----------
  function disarmBridge(token) {
    try {
      window.postMessage(
        { source: 'AUT_SUPER_CONTENT', type: 'DISARM_EXPORT', token: token || '' },
        window.location.origin
      );
    } catch (_) {
      // ignore
    }
  }

  function armBridge(token, ttlMs = 60000) {
    return new Promise((resolve) => {
      let done = false;
      const timer = setTimeout(() => {
        if (done) return;
        done = true;
        window.removeEventListener('message', onMsg);
        resolve(false);
      }, 2200);

      function onMsg(event) {
        if (event.source !== window || event.origin !== window.location.origin) return;
        const msg = event.data;
        if (msg && msg.source === 'AUT_SUPER_EXPORT_BRIDGE' && msg.type === 'ARMED' && msg.token === token) {
          if (done) return;
          done = true;
          clearTimeout(timer);
          window.removeEventListener('message', onMsg);
          resolve(true);
        }
      }

      window.addEventListener('message', onMsg);
      window.postMessage(
        { source: 'AUT_SUPER_CONTENT', type: 'ARM_EXPORT', token, ttlMs },
        window.location.origin
      );
    });
  }

  function waitForCapturedExport(token, timeoutMs = 55000) {
    return new Promise((resolve, reject) => {
      let done = false;
      const timer = setTimeout(() => {
        if (done) return;
        done = true;
        window.removeEventListener('message', onMsg);
        disarmBridge(token);
        reject(new Error('iinvision tardó demasiado en generar el archivo Excel.'));
      }, timeoutMs);

      function onMsg(event) {
        if (event.source !== window || event.origin !== window.location.origin) return;
        const msg = event.data;
        if (!msg || msg.source !== 'AUT_SUPER_EXPORT_BRIDGE' || msg.token !== token) return;
        if (msg.type === 'EXPORT_CAPTURED') {
          if (done) return;
          done = true;
          clearTimeout(timer);
          window.removeEventListener('message', onMsg);
          resolve({ filename: msg.filename || 'Items.xlsx', dataUrl: msg.dataUrl || '' });
        } else if (msg.type === 'EXPORT_ERROR') {
          if (done) return;
          done = true;
          clearTimeout(timer);
          window.removeEventListener('message', onMsg);
          reject(new Error(msg.error || 'No se pudo capturar el archivo Excel.'));
        }
      }

      window.addEventListener('message', onMsg);
    });
  }

  async function reportProgress(projectId, phase, detail, pct) {
    const u = ensureUi();
    u.toastSub.textContent = `Proyecto ${projectId}`;
    u.toastMsg.textContent = detail;
    u.barFill.style.width = `${Math.max(8, Math.min(100, pct || 15))}%`;
    try {
      await chrome.storage.local.set({
        [PROGRESS_KEY]: {
          projectId,
          phase,
          detail,
          pct: Math.max(8, Math.min(100, pct || 15)),
          updatedAt: Date.now(),
        },
      });
    } catch (_) {
      // ignore
    }
  }

  async function waitForSearchUi(projectId, timeoutMs = 22000) {
    const start = Date.now();
    let triedExpandSidebar = false;
    let triedExpandBatch = false;

    while (Date.now() - start < timeoutMs) {
      if (cancelled) return { status: 'cancelled' };
      if (DOM.isLoginPage(document, location.href)) return { status: 'login_required' };

      const textarea = DOM.findProjectsTextarea(document);
      const searchBtn = DOM.findSearchButton(document);
      if (textarea && searchBtn) {
        return { status: 'ready', textarea, searchBtn };
      }

      const elapsed = Date.now() - start;
      if (!textarea && !triedExpandSidebar && elapsed > 2000) {
        triedExpandSidebar = true;
        const toggleBtn = DOM.findSidebarToggleButton(document);
        if (toggleBtn) toggleBtn.click();
      } else if (!textarea && !triedExpandBatch && elapsed > 3500) {
        triedExpandBatch = true;
        const batchHdr = DOM.findBatchSectionHeader(document);
        if (batchHdr) batchHdr.click();
      }

      await sleep(250);
    }

    if (DOM.isLoginPage(document, location.href)) return { status: 'login_required' };
    return { status: 'timeout' };
  }

  async function waitForGridResults(projectId, beforeSignature, timeoutMs = 32000) {
    await sleep(350);
    const start = Date.now();
    let sawLoading = false;
    let emptySince = 0;

    while (Date.now() - start < timeoutMs) {
      if (cancelled) return { status: 'cancelled' };
      if (DOM.isLoginPage(document, location.href)) return { status: 'login_required' };

      const snap = DOM.getGridSnapshot(document);
      if (snap.loading) {
        sawLoading = true;
        emptySince = 0;
        await sleep(220);
        continue;
      }

      if (DOM.snapshotMatchesProject(snap, projectId, beforeSignature)) {
        // Confirmación breve para asegurar que Kendo terminó de renderizar
        await sleep(280);
        const confirm = DOM.getGridSnapshot(document);
        if (!confirm.loading && confirm.rowCount > 0) {
          return { status: 'ok', snapshot: confirm };
        }
      }

      if (snap.noRecords) {
        if (!emptySince) emptySince = Date.now();
        const neededWait = sawLoading ? 550 : 1400;
        if (Date.now() - emptySince >= neededWait) {
          return { status: 'empty', snapshot: snap };
        }
      } else {
        emptySince = 0;
      }

      await sleep(220);
    }

    const lastSnap = DOM.getGridSnapshot(document);
    if (lastSnap.rowCount > 0 && !lastSnap.loading && (lastSnap.firstProject === projectId || lastSnap.firstUnique.startsWith(projectId))) {
      return { status: 'ok', snapshot: lastSnap };
    }
    return { status: 'timeout', snapshot: lastSnap };
  }

  function dispatchContextMenuOn(target) {
    if (!target) return;
    if (typeof target.scrollIntoView === 'function') {
      try {
        target.scrollIntoView({ block: 'center', inline: 'nearest' });
      } catch (_) {
        // ignore
      }
    }
    const rect = target.getBoundingClientRect();
    const rawX = Math.round(rect.left + Math.min(rect.width / 2, 60));
    const rawY = Math.round(rect.top + rect.height / 2);
    const clientX = Math.max(12, Math.min((window.innerWidth || 1200) - 12, rawX));
    const clientY = Math.max(12, Math.min((window.innerHeight || 800) - 12, rawY));
    target.dispatchEvent(
      new MouseEvent('contextmenu', {
        bubbles: true,
        cancelable: true,
        view: window,
        button: 2,
        buttons: 2,
        clientX,
        clientY,
      })
    );
  }

  async function openExcelContextMenu(timeoutMs = 4500) {
    const cell = DOM.findContextMenuTargetCell(document);
    if (!cell) return null;

    dispatchContextMenuOn(cell);
    const start = Date.now();
    let retriedRow = false;

    while (Date.now() - start < timeoutMs) {
      if (cancelled) return null;
      const item = DOM.findExcelMenuItem(document);
      if (item) return item;

      if (!retriedRow && Date.now() - start > 1100) {
        retriedRow = true;
        const row = cell.closest('tr');
        dispatchContextMenuOn(row || cell);
      }
      await sleep(140);
    }
    return null;
  }

  async function ensureAllRowsSelected() {
    const selectAll = DOM.findSelectAllCheckbox(document);
    if (!selectAll) {
      throw new Error('No se encontró el check "Seleccionar todo" en la tabla de iinvision.');
    }
    if (!selectAll.checked || !DOM.hasSelectedRows(document)) {
      selectAll.click();
      await sleep(280);
      if (!selectAll.checked || !DOM.hasSelectedRows(document)) {
        selectAll.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
        await sleep(260);
      }
    }
  }

  async function finishJob(projectId, payload) {
    disarmBridge(activeToken);
    activeToken = '';
    const result = {
      projectId,
      ...payload,
      completedAt: Date.now(),
    };
    try {
      // Transferencia directa en memoria por IPC (0 escritura a disco, sin límite de 10 MB de storage.local)
      await chrome.runtime.sendMessage({
        type: 'IINVISION_EXPORT_COMPLETE',
        projectId,
        ok: Boolean(result.ok),
        result,
      });
    } catch (_) {
      // Respaldo a storage solo si falló el canal directo
      try {
        await chrome.storage.local.set({ [RESULT_KEY]: result });
      } catch (storageErr) {
        try {
          await chrome.storage.local.set({
            [RESULT_KEY]: {
              projectId,
              ok: false,
              error: `El archivo Excel es demasiado grande para almacenamiento local: ${storageErr && storageErr.message ? storageErr.message : storageErr}`,
              completedAt: Date.now(),
            },
          });
        } catch (_) {
          // ignore
        }
      }
    }
  }

  async function runExtraction(projectId) {
    if (running || !DOM) return;
    running = true;
    cancelled = false;

    const u = ensureUi();
    u.toast.hidden = false;
    u.pill.classList.remove('as-ok', 'as-warn');
    u.pill.classList.add('as-busy');
    u.pillText.textContent = 'Extrayendo…';
    u.pillBadge.textContent = projectId;

    try {
      await reportProgress(projectId, 'waiting_ui', `Abriendo buscador de iinvision para el proyecto ${projectId}…`, 18);

      const uiState = await waitForSearchUi(projectId, 22000);
      if (uiState.status === 'cancelled') return;

      if (uiState.status === 'login_required') {
        u.pill.classList.remove('as-busy');
        u.pill.classList.add('as-warn');
        u.pillText.textContent = 'Inicia sesión';
        await reportProgress(
          projectId,
          'login_required',
          'Inicia sesión en iinvision; la extracción continuará automáticamente al entrar.',
          22
        );
        running = false;
        watchForPostLoginItemPage(projectId);
        return;
      }

      if (uiState.status !== 'ready') {
        throw new Error('No se encontró el buscador de proyectos en iinvision (/Item). Verifica tu sesión.');
      }

      await reportProgress(projectId, 'searching', `Buscando proyecto ${projectId} en iinvision…`, 34);
      const beforeSnap = DOM.getGridSnapshot(document);

      // Limpiar cualquier texto residual en campos hermanos de lote sin tocar el almacén (WH)
      for (const siblingTa of DOM.findSiblingBatchTextareas(document, uiState.textarea)) {
        if ((siblingTa.value || '').trim()) {
          DOM.setInputValue(siblingTa, '');
        }
      }

      DOM.setInputValue(uiState.textarea, projectId);
      await sleep(160);
      uiState.searchBtn.click();

      const searchRes = await waitForGridResults(projectId, beforeSnap.signature, 32000);
      if (searchRes.status === 'cancelled') return;

      if (searchRes.status === 'login_required') {
        u.pill.classList.remove('as-busy');
        u.pill.classList.add('as-warn');
        u.pillText.textContent = 'Inicia sesión';
        await reportProgress(
          projectId,
          'login_required',
          'Tu sesión en iinvision expiró. Inicia sesión para continuar automáticamente.',
          25
        );
        running = false;
        watchForPostLoginItemPage(projectId);
        return;
      }

      if (searchRes.status === 'empty') {
        throw new Error(
          `No se encontraron equipos para el proyecto ${projectId} en iinvision. Verifica el número y que tu almacén (WH) esté activo.`
        );
      }

      if (searchRes.status !== 'ok') {
        throw new Error(`iinvision tardó demasiado en cargar los equipos del proyecto ${projectId}.`);
      }

      const totalFound = searchRes.snapshot.totalItems || searchRes.snapshot.rowCount;
      await reportProgress(
        projectId,
        'selecting',
        `${totalFound} equipos encontrados — seleccionando todo y exportando Excel…`,
        56
      );

      await ensureAllRowsSelected();

      // Armar el puente de captura en memoria ANTES de pulsar "Excel"
      const token = `as_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`;
      activeToken = token;
      let armed = await armBridge(token, 60000);
      if (!armed) {
        await sleep(250);
        armed = await armBridge(token, 60000);
      }
      if (!armed) {
        throw new Error('No se pudo activar el capturador de Excel en iinvision. Recarga la extensión e intenta de nuevo.');
      }

      const exportPromise = waitForCapturedExport(token, 55000);

      // Abrir menú contextual (clic derecho en la tabla) y pulsar "Excel"
      let excelMenuItem = await openExcelContextMenu(4500);
      if (cancelled) return;
      if (excelMenuItem && DOM.isMenuItemDisabled(excelMenuItem)) {
        // Reintentar selección si Kendo dejó "Excel" deshabilitado
        await ensureAllRowsSelected();
        excelMenuItem = await openExcelContextMenu(3500);
      }
      if (!excelMenuItem || DOM.isMenuItemDisabled(excelMenuItem)) {
        throw new Error('No se pudo activar la opción "Excel" en el menú contextual de la tabla.');
      }

      await reportProgress(
        projectId,
        'exporting',
        `Generando Excel completo (${totalFound} equipos) en iinvision…`,
        74
      );
      excelMenuItem.click();

      const captured = await exportPromise;
      if (cancelled) return;
      if (!captured || !captured.dataUrl) {
        throw new Error('El archivo Excel capturado desde iinvision llegó vacío.');
      }

      u.pill.classList.remove('as-busy');
      u.pill.classList.add('as-ok');
      u.pillText.textContent = 'Excel listo';
      await reportProgress(projectId, 'done', `Excel capturado (${totalFound} equipos). Volviendo al tablero…`, 96);

      await finishJob(projectId, {
        ok: true,
        fileName: captured.filename,
        dataUrl: captured.dataUrl,
        totalItems: totalFound,
      });
    } catch (err) {
      if (cancelled) return;
      u.pill.classList.remove('as-busy');
      u.pill.classList.add('as-warn');
      u.pillText.textContent = 'Aviso';
      const errMsg = err && err.message ? err.message : String(err);
      u.toastMsg.textContent = errMsg;
      await finishJob(projectId, {
        ok: false,
        error: errMsg,
      });
    } finally {
      running = false;
    }
  }

  let loginWatcher = null;
  function watchForPostLoginItemPage(projectId) {
    if (loginWatcher) clearInterval(loginWatcher);
    const started = Date.now();
    loginWatcher = setInterval(() => {
      if (running || Date.now() - started > 4 * 60 * 1000) {
        clearInterval(loginWatcher);
        loginWatcher = null;
        return;
      }
      if (!DOM.isLoginPage(document, location.href) && DOM.findProjectsTextarea(document)) {
        clearInterval(loginWatcher);
        loginWatcher = null;
        runExtraction(projectId);
      }
    }, 900);
  }

  // Verificar si ESTA pestaña exacta fue abierta por Aut Super para una revisión automática
  async function checkAssignedJob() {
    if (!DOM) return;
    try {
      const res = await chrome.runtime.sendMessage({ type: 'CHECK_IINVISION_JOB' });
      if (res && res.active && res.projectId) {
        runExtraction(res.projectId);
      }
    } catch (_) {
      // Uso manual normal de iinvision: no hacer nada
    }
  }

  checkAssignedJob();
})();
