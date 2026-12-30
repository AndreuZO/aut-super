// Service worker minimalista de Aut Super:
// 1. Abre o enfoca el tablero principal (dashboard.html).
// 2. Coordina la extracción automática del Excel en iinvision (/Item) en una pestaña temporal.
// 3. Coordina la verificación en OneDrive cerrando la pestaña temporal y volviendo al tablero al terminar.
// 0 llamadas de red, permiso único: storage.
'use strict';

const PENDING_KEY = 'autSuperPendingScan';
const PROGRESS_KEY = 'autSuperScanProgress';

const PENDING_IINVISION_KEY = 'autSuperPendingIinvision';
const IINVISION_PROGRESS_KEY = 'autSuperIinvisionProgress';
const IINVISION_RESULT_KEY = 'autSuperIinvisionResult';
const IINVISION_ITEM_URL = 'https://iinvision.epcglobalsolutions.com/Item';
const IINVISION_JOB_TTL_MS = 5 * 60 * 1000;

/**
 * Abre el tablero principal de Aut Super (o enfoca una pestaña ya abierta de la propia extensión).
 * @param {string} [projectId] Número de proyecto opcional para pasar por hash.
 */
async function abrirTablero(projectId) {
  const base = chrome.runtime.getURL('dashboard.html');
  const url = projectId ? `${base}#proyecto=${encodeURIComponent(projectId)}` : base;

  try {
    const existentes = await chrome.tabs.query({ url: `${base}*` });
    if (existentes && existentes.length > 0) {
      const tab = existentes[0];
      await chrome.tabs.update(tab.id, { active: true, ...(projectId ? { url } : {}) });
      if (tab.windowId != null) {
        await chrome.windows.update(tab.windowId, { focused: true }).catch(() => {});
      }
      return;
    }
  } catch (_) {
    // Fallback: abrir pestaña nueva
  }

  await chrome.tabs.create({ url });
}

// ---------- Coordinación de OneDrive ----------

/**
 * Inicia un escaneo automático abriendo la carpeta de OneDrive en una pestaña activa temporal
 * para que SharePoint cargue todos los lotes (30, 60, 90, 168+) a máxima velocidad sin bloqueos de Chrome.
 * Al terminar, devuelve automáticamente el foco al tablero y cierra la pestaña temporal.
 */
async function iniciarEscaneoSilencioso(projectId, url, dashboardTabId, dashboardWindowId) {
  const prev = await chrome.storage.local.get([PENDING_KEY]);
  const prevTabId = prev && prev[PENDING_KEY] && prev[PENDING_KEY].backgroundTabId;
  if (prevTabId != null) {
    await chrome.tabs.remove(prevTabId).catch(() => {});
  }

  const tab = await chrome.tabs.create({ url, active: true });
  const now = Date.now();
  await chrome.storage.local.set({
    [PENDING_KEY]: {
      projectId,
      requestedAt: now,
      backgroundTabId: tab.id,
      dashboardTabId: dashboardTabId != null ? dashboardTabId : null,
      dashboardWindowId: dashboardWindowId != null ? dashboardWindowId : null,
      silent: false,
      woke: true,
    },
    [PROGRESS_KEY]: {
      projectId,
      phase: 'opening',
      count: 0,
      pct: 12,
      updatedAt: now,
    },
  });
  return { ok: true, tabId: tab.id };
}

/**
 * Respaldo para reactivar la pestaña de escaneo si el usuario cambió de pestaña antes de terminar.
 */
async function despertarPestanaEscaneo() {
  const data = await chrome.storage.local.get([PENDING_KEY]);
  const pending = data && data[PENDING_KEY];
  const bgId = pending && pending.backgroundTabId;
  if (bgId == null) return { ok: false };
  try {
    await chrome.tabs.update(bgId, { active: true });
    await chrome.storage.local.set({
      [PENDING_KEY]: { ...pending, woke: true },
    });
    return { ok: true };
  } catch (_) {
    return { ok: false };
  }
}

/**
 * Devuelve el foco al tablero de Aut Super y cierra la pestaña temporal de OneDrive.
 * Siempre cierra únicamente la pestaña temporal creada por la extensión (bgId), nunca las del usuario.
 */
async function finalizarEscaneoSilencioso() {
  const data = await chrome.storage.local.get([PENDING_KEY]);
  const pending = data && data[PENDING_KEY];
  const bgId = pending && pending.backgroundTabId;
  const dashId = pending && pending.dashboardTabId;
  const dashWinId = pending && pending.dashboardWindowId;

  await chrome.storage.local.remove([PENDING_KEY, PROGRESS_KEY]);
  if (dashId != null) {
    await chrome.tabs.update(dashId, { active: true }).catch(() => {});
  }
  if (dashWinId != null) {
    await chrome.windows.update(dashWinId, { focused: true }).catch(() => {});
  }
  if (bgId != null) {
    await chrome.tabs.remove(bgId).catch(() => {});
  }
}

async function enfocarPestanaEscaneo() {
  const data = await chrome.storage.local.get([PENDING_KEY]);
  const bgId = data && data[PENDING_KEY] && data[PENDING_KEY].backgroundTabId;
  if (bgId != null) {
    await chrome.tabs.update(bgId, { active: true }).catch(() => {});
    return { ok: true };
  }
  return { ok: false };
}

// ---------- Coordinación de iinvision (/Item -> Excel) ----------

/**
 * Abre una pestaña temporal en iinvision (/Item) para buscar el proyecto y capturar su Excel.
 * Solo esa pestaña temporal ejecutará la automatización (validada por tabId).
 */
async function iniciarExtraccionIinvision(projectId, autoVerifyOneDrive, dashboardTabId, dashboardWindowId) {
  const prev = await chrome.storage.local.get([PENDING_IINVISION_KEY, PENDING_KEY]);
  const prevInvTabId = prev && prev[PENDING_IINVISION_KEY] && prev[PENDING_IINVISION_KEY].iinvisionTabId;
  if (prevInvTabId != null) {
    await chrome.tabs.remove(prevInvTabId).catch(() => {});
  }
  const prevOdTabId = prev && prev[PENDING_KEY] && prev[PENDING_KEY].backgroundTabId;
  if (prevOdTabId != null) {
    await chrome.tabs.remove(prevOdTabId).catch(() => {});
  }

  await chrome.storage.local.remove([PENDING_KEY, PROGRESS_KEY, IINVISION_RESULT_KEY]);

  const tab = await chrome.tabs.create({ url: IINVISION_ITEM_URL, active: true });
  const now = Date.now();
  await chrome.storage.local.set({
    [PENDING_IINVISION_KEY]: {
      projectId,
      autoVerifyOneDrive: autoVerifyOneDrive !== false,
      requestedAt: now,
      iinvisionTabId: tab.id,
      dashboardTabId: dashboardTabId != null ? dashboardTabId : null,
      dashboardWindowId: dashboardWindowId != null ? dashboardWindowId : null,
    },
    [IINVISION_PROGRESS_KEY]: {
      projectId,
      phase: 'opening',
      detail: `Abriendo iinvision para el proyecto ${projectId}…`,
      pct: 12,
      updatedAt: now,
    },
  });
  return { ok: true, tabId: tab.id };
}

/**
 * Verifica si la pestaña remitente es exactamente la pestaña temporal asignada a una extracción activa.
 */
async function consultarTrabajoIinvision(senderTabId) {
  if (senderTabId == null) return { active: false };
  const data = await chrome.storage.local.get([PENDING_IINVISION_KEY]);
  const pending = data && data[PENDING_IINVISION_KEY];
  if (!pending || pending.iinvisionTabId !== senderTabId) return { active: false };
  if (Date.now() - (pending.requestedAt || 0) > IINVISION_JOB_TTL_MS) {
    await chrome.storage.local.remove([PENDING_IINVISION_KEY, IINVISION_PROGRESS_KEY]);
    return { active: false };
  }
  return {
    active: true,
    projectId: pending.projectId,
    autoVerifyOneDrive: pending.autoVerifyOneDrive !== false,
  };
}

/**
 * Entrega el resultado de iinvision directamente al tablero por IPC en memoria (sin saturar storage.local),
 * devuelve el foco al tablero y cierra la pestaña temporal de iinvision.
 * @param {object|null} [result]
 */
async function finalizarExtraccionIinvision(result) {
  const data = await chrome.storage.local.get([PENDING_IINVISION_KEY]);
  const pending = data && data[PENDING_IINVISION_KEY];
  const invTabId = pending && pending.iinvisionTabId;
  const dashId = pending && pending.dashboardTabId;
  const dashWinId = pending && pending.dashboardWindowId;

  await chrome.storage.local.remove([PENDING_IINVISION_KEY, IINVISION_PROGRESS_KEY]);

  if (dashId != null) {
    await chrome.tabs.update(dashId, { active: true }).catch(() => {});
  }
  if (dashWinId != null) {
    await chrome.windows.update(dashWinId, { focused: true }).catch(() => {});
  }

  // Entregar resultado directamente en memoria al tablero (evita límite de 10 MB de storage.local)
  if (result) {
    let delivered = false;
    if (dashId != null) {
      try {
        const ack = await chrome.tabs.sendMessage(dashId, { type: 'IINVISION_RESULT', result });
        delivered = Boolean(ack && ack.received);
      } catch (_) {
        delivered = false;
      }
    }
    if (!delivered) {
      try {
        await chrome.storage.local.set({ [IINVISION_RESULT_KEY]: result });
      } catch (err) {
        if (dashId != null) {
          await chrome.tabs.sendMessage(dashId, {
            type: 'IINVISION_RESULT',
            result: {
              projectId: result.projectId || '',
              ok: false,
              error: `No se pudo transferir el Excel: ${err && err.message ? err.message : err}`,
              completedAt: Date.now(),
            },
          }).catch(() => {});
        }
      }
    }
  }

  if (invTabId != null) {
    await chrome.tabs.remove(invTabId).catch(() => {});
  }
}

async function enfocarPestanaIinvision() {
  const data = await chrome.storage.local.get([PENDING_IINVISION_KEY]);
  const invTabId = data && data[PENDING_IINVISION_KEY] && data[PENDING_IINVISION_KEY].iinvisionTabId;
  if (invTabId != null) {
    await chrome.tabs.update(invTabId, { active: true }).catch(() => {});
    return { ok: true };
  }
  return { ok: false };
}

chrome.action.onClicked.addListener(() => {
  abrirTablero();
});

// Si alguna pestaña temporal se cierra manualmente antes de terminar, avisar al tablero para detener la animación
chrome.tabs.onRemoved.addListener(async (closedTabId) => {
  const data = await chrome.storage.local.get([PENDING_KEY, PENDING_IINVISION_KEY]);

  const pendingOd = data && data[PENDING_KEY];
  if (pendingOd && pendingOd.backgroundTabId === closedTabId) {
    await chrome.storage.local.set({
      [PROGRESS_KEY]: {
        projectId: pendingOd.projectId || '',
        phase: 'closed',
        count: 0,
        pct: 0,
        updatedAt: Date.now(),
      },
    });
    await chrome.storage.local.remove(PENDING_KEY);
  }

  const pendingInv = data && data[PENDING_IINVISION_KEY];
  if (pendingInv && pendingInv.iinvisionTabId === closedTabId) {
    await chrome.storage.local.set({
      [IINVISION_PROGRESS_KEY]: {
        projectId: pendingInv.projectId || '',
        phase: 'closed',
        detail: 'Se cerró la pestaña de iinvision antes de terminar.',
        pct: 0,
        updatedAt: Date.now(),
      },
    });
    await chrome.storage.local.remove(PENDING_IINVISION_KEY);
  }
});

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  if (!msg || !msg.type) return false;

  if (msg.type === 'OPEN_DASHBOARD') {
    abrirTablero(msg.projectId || '').then(() => sendResponse({ ok: true }));
    return true;
  }

  // --- Mensajes OneDrive ---
  if (msg.type === 'START_ONEDRIVE_SCAN' && msg.url) {
    const dashboardTabId = sender && sender.tab ? sender.tab.id : null;
    const dashboardWindowId = sender && sender.tab ? sender.tab.windowId : null;
    iniciarEscaneoSilencioso(msg.projectId || '', msg.url, dashboardTabId, dashboardWindowId)
      .then((res) => sendResponse(res))
      .catch((err) => sendResponse({ ok: false, error: err && err.message ? err.message : String(err) }));
    return true;
  }

  if (msg.type === 'CHECK_ONEDRIVE_JOB') {
    const tabId = sender && sender.tab ? sender.tab.id : null;
    (async () => {
      if (tabId == null) return { active: false };
      const data = await chrome.storage.local.get([PENDING_KEY]);
      const pending = data && data[PENDING_KEY];
      if (!pending || pending.backgroundTabId !== tabId) return { active: false };
      if (Date.now() - (pending.requestedAt || 0) > IINVISION_JOB_TTL_MS) {
        await chrome.storage.local.remove([PENDING_KEY, PROGRESS_KEY]);
        return { active: false };
      }
      return { active: true, projectId: pending.projectId };
    })()
      .then((res) => sendResponse(res))
      .catch(() => sendResponse({ active: false }));
    return true;
  }

  if (msg.type === 'WAKE_SCAN_TAB') {
    despertarPestanaEscaneo().then((res) => sendResponse(res));
    return true;
  }

  if (msg.type === 'SCAN_COMPLETE' || msg.type === 'CANCEL_ONEDRIVE_SCAN') {
    finalizarEscaneoSilencioso().then(() => sendResponse({ ok: true }));
    return true;
  }

  if (msg.type === 'FOCUS_SCAN_TAB') {
    enfocarPestanaEscaneo().then((res) => sendResponse(res));
    return true;
  }

  // --- Mensajes iinvision ---
  if (msg.type === 'START_IINVISION_REVIEW' && msg.projectId) {
    const dashboardTabId = sender && sender.tab ? sender.tab.id : null;
    const dashboardWindowId = sender && sender.tab ? sender.tab.windowId : null;
    iniciarExtraccionIinvision(msg.projectId, msg.autoVerifyOneDrive, dashboardTabId, dashboardWindowId)
      .then((res) => sendResponse(res))
      .catch((err) => sendResponse({ ok: false, error: err && err.message ? err.message : String(err) }));
    return true;
  }

  if (msg.type === 'CHECK_IINVISION_JOB') {
    const tabId = sender && sender.tab ? sender.tab.id : null;
    consultarTrabajoIinvision(tabId)
      .then((res) => sendResponse(res))
      .catch(() => sendResponse({ active: false }));
    return true;
  }

  if (msg.type === 'IINVISION_EXPORT_COMPLETE') {
    finalizarExtraccionIinvision(msg.result || null).then(() => sendResponse({ ok: true }));
    return true;
  }

  if (msg.type === 'CANCEL_IINVISION_REVIEW') {
    finalizarExtraccionIinvision(null).then(() => sendResponse({ ok: true }));
    return true;
  }

  if (msg.type === 'FOCUS_IINVISION_TAB') {
    enfocarPestanaIinvision().then((res) => sendResponse(res));
    return true;
  }

  return false;
});
