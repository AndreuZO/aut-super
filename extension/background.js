// Service worker minimalista de Aut Super: abre o enfoca la página del tablero de cierre.
// No realiza llamadas de red ni lee pestañas externas.
'use strict';

/**
 * Abre el tablero principal de Aut Super (o enfoca una pestaña ya abierta de la propia extensión).
 * @param {string} [projectId] Número de proyecto opcional para pasar por hash.
 */
async function abrirTablero(projectId) {
  const base = chrome.runtime.getURL('dashboard.html');
  const url = projectId ? `${base}#proyecto=${encodeURIComponent(projectId)}` : base;

  try {
    // chrome.tabs.query sin permiso "tabs" solo devuelve pestañas de la propia extensión.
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
    // Si falla la consulta, simplemente abrimos una pestaña nueva.
  }

  await chrome.tabs.create({ url });
}

chrome.action.onClicked.addListener(() => {
  abrirTablero();
});

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (msg && msg.type === 'OPEN_DASHBOARD') {
    abrirTablero(msg.projectId || '').then(() => sendResponse({ ok: true }));
    return true;
  }
  return false;
});
