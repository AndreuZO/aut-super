// Service worker minimalista de Aut Super:
// 1. Abre o enfoca el tablero principal (dashboard.html).
// 2. Coordina la verificación silenciosa en segundo plano de OneDrive sin cambiar de pestaña ni abrir ventanas.
// 0 llamadas de red, permiso único: storage.
'use strict';

const PENDING_KEY = 'autSuperPendingScan';
const PROGRESS_KEY = 'autSuperScanProgress';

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

/**
 * Inicia un escaneo silencioso de OneDrive en una pestaña en segundo plano (active: false),
 * de modo que el usuario permanece siempre en el tablero viendo la animación de comprobación.
 * @param {string} projectId
 * @param {string} url
 */
async function iniciarEscaneoSilencioso(projectId, url) {
  const prev = await chrome.storage.local.get([PENDING_KEY]);
  const prevTabId = prev && prev[PENDING_KEY] && prev[PENDING_KEY].backgroundTabId;
  if (prevTabId != null) {
    await chrome.tabs.remove(prevTabId).catch(() => {});
  }

  // Crear pestaña en segundo plano SIN quitar el foco del tablero actual
  const tab = await chrome.tabs.create({ url, active: false });
  const now = Date.now();
  await chrome.storage.local.set({
    [PENDING_KEY]: {
      projectId,
      requestedAt: now,
      backgroundTabId: tab.id,
      silent: true,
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
 * Cierra la pestaña silenciosa temporal una vez que OneDrive terminó de reportar el listado.
 * Siempre cierra únicamente la pestaña temporal creada por la extensión (bgId), nunca las del usuario.
 */
async function finalizarEscaneoSilencioso() {
  const data = await chrome.storage.local.get([PENDING_KEY]);
  const pending = data && data[PENDING_KEY];
  const bgId = pending && pending.backgroundTabId;
  await chrome.storage.local.remove([PENDING_KEY, PROGRESS_KEY]);
  if (bgId != null) {
    await chrome.tabs.remove(bgId).catch(() => {});
  }
}

/**
 * Enfoca la pestaña en segundo plano (respaldo si OneDrive pidió inicio de sesión/MFA).
 */
async function enfocarPestanaEscaneo() {
  const data = await chrome.storage.local.get([PENDING_KEY]);
  const bgId = data && data[PENDING_KEY] && data[PENDING_KEY].backgroundTabId;
  if (bgId != null) {
    await chrome.tabs.update(bgId, { active: true }).catch(() => {});
    return { ok: true };
  }
  return { ok: false };
}

chrome.action.onClicked.addListener(() => {
  abrirTablero();
});

// Si la pestaña silenciosa se cierra manualmente antes de terminar, avisar al tablero para detener la animación
chrome.tabs.onRemoved.addListener(async (closedTabId) => {
  const data = await chrome.storage.local.get([PENDING_KEY]);
  const pending = data && data[PENDING_KEY];
  if (pending && pending.backgroundTabId === closedTabId) {
    await chrome.storage.local.set({
      [PROGRESS_KEY]: {
        projectId: pending.projectId || '',
        phase: 'closed',
        count: 0,
        pct: 0,
        updatedAt: Date.now(),
      },
    });
    await chrome.storage.local.remove(PENDING_KEY);
  }
});

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (!msg || !msg.type) return false;

  if (msg.type === 'OPEN_DASHBOARD') {
    abrirTablero(msg.projectId || '').then(() => sendResponse({ ok: true }));
    return true;
  }

  if (msg.type === 'START_ONEDRIVE_SCAN' && msg.url) {
    iniciarEscaneoSilencioso(msg.projectId || '', msg.url)
      .then((res) => sendResponse(res))
      .catch((err) => sendResponse({ ok: false, error: err && err.message ? err.message : String(err) }));
    return true;
  }

  if (msg.type === 'SCAN_COMPLETE') {
    finalizarEscaneoSilencioso().then(() => sendResponse({ ok: true }));
    return true;
  }

  if (msg.type === 'CANCEL_ONEDRIVE_SCAN') {
    finalizarEscaneoSilencioso().then(() => sendResponse({ ok: true }));
    return true;
  }

  if (msg.type === 'FOCUS_SCAN_TAB') {
    enfocarPestanaEscaneo().then((res) => sendResponse(res));
    return true;
  }

  return false;
});
