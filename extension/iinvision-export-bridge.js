// Puente ligero en el mundo MAIN de iinvision.epcglobalsolutions.com.
// Permanece 100% INACTIVO durante el uso normal de iinvision.
// Solo se activa bajo demanda (con token de un solo uso) durante la exportación automática
// de Aut Super para recibir el archivo .xlsx en memoria sin ensuciar la carpeta Descargas.
// 0 llamadas de red, 0 permisos extra, se desactiva y restaura inmediatamente al capturar.
(() => {
  'use strict';
  if (window.__autSuperExportBridgeReady) return;
  window.__autSuperExportBridgeReady = true;

  const EXCEL_EXT_RE = /\.(xlsx|xls|csv)$/i;
  const EXCEL_MIME_RE = /spreadsheetml\.sheet|vnd\.ms-excel|text\/csv/i;

  let active = null; // { token, timer, origDispatch, origClick, origCreateObjectURL, blobMap }

  function isExcelLink(downloadName, href) {
    const dl = String(downloadName || '').trim();
    const h = String(href || '').trim();
    if (!h) return false;
    if (!h.startsWith('data:') && !h.startsWith('blob:')) return false;
    return EXCEL_EXT_RE.test(dl) || EXCEL_MIME_RE.test(h.slice(0, 120));
  }

  function disarm() {
    if (!active) return;
    const state = active;
    active = null;
    clearTimeout(state.timer);
    try {
      EventTarget.prototype.dispatchEvent = state.origDispatch;
    } catch (_) {
      // ignore
    }
    try {
      HTMLAnchorElement.prototype.click = state.origClick;
    } catch (_) {
      // ignore
    }
    try {
      URL.createObjectURL = state.origCreateObjectURL;
    } catch (_) {
      // ignore
    }
    state.blobMap.clear();
  }

  function emitCaptured(token, filename, dataUrl) {
    window.postMessage(
      {
        source: 'AUT_SUPER_EXPORT_BRIDGE',
        type: 'EXPORT_CAPTURED',
        token,
        filename: filename || 'Items.xlsx',
        dataUrl,
      },
      window.location.origin
    );
  }

  function emitError(token, error) {
    window.postMessage(
      {
        source: 'AUT_SUPER_EXPORT_BRIDGE',
        type: 'EXPORT_ERROR',
        token,
        error: String(error || 'Error al capturar el Excel.'),
      },
      window.location.origin
    );
  }

  function handleAnchorTrigger(anchor, state) {
    if (!anchor || anchor.tagName !== 'A') return false;
    const download = anchor.download || anchor.getAttribute('download') || '';
    const href = anchor.href || anchor.getAttribute('href') || '';
    if (!isExcelLink(download, href)) return false;

    const { token, blobMap } = state;
    if (href.startsWith('data:')) {
      disarm();
      emitCaptured(token, download, href);
      return true;
    }

    if (href.startsWith('blob:') && blobMap.has(href)) {
      const blob = blobMap.get(href);
      disarm();
      try {
        const reader = new FileReader();
        reader.onload = () => emitCaptured(token, download, String(reader.result || ''));
        reader.onerror = () => emitError(token, 'No se pudo leer el archivo Excel generado.');
        reader.readAsDataURL(blob);
        return true;
      } catch (err) {
        emitError(token, err && err.message ? err.message : err);
        return true;
      }
    }

    return false;
  }

  function arm(token, ttlMs) {
    disarm();
    const state = {
      token,
      origDispatch: EventTarget.prototype.dispatchEvent,
      origClick: HTMLAnchorElement.prototype.click,
      origCreateObjectURL: URL.createObjectURL,
      blobMap: new Map(),
      timer: null,
    };

    const maxWait = Math.min(90000, Math.max(10000, Number(ttlMs) || 60000));
    state.timer = setTimeout(() => {
      if (active === state) disarm();
    }, maxWait);

    URL.createObjectURL = function (obj) {
      const url = state.origCreateObjectURL.call(URL, obj);
      if (active === state && typeof Blob !== 'undefined' && obj instanceof Blob) {
        state.blobMap.set(url, obj);
      }
      return url;
    };

    EventTarget.prototype.dispatchEvent = function (ev) {
      if (active === state && this && this.tagName === 'A' && ev && ev.type === 'click') {
        if (handleAnchorTrigger(this, state)) return false;
      }
      return state.origDispatch.apply(this, arguments);
    };

    HTMLAnchorElement.prototype.click = function () {
      if (active === state && this && this.tagName === 'A') {
        if (handleAnchorTrigger(this, state)) return;
      }
      return state.origClick.apply(this, arguments);
    };

    active = state;
    window.postMessage(
      {
        source: 'AUT_SUPER_EXPORT_BRIDGE',
        type: 'ARMED',
        token,
      },
      window.location.origin
    );
  }

  window.addEventListener('message', (event) => {
    if (event.source !== window || event.origin !== window.location.origin) return;
    const msg = event.data;
    if (!msg || msg.source !== 'AUT_SUPER_CONTENT') return;

    if (msg.type === 'ARM_EXPORT' && typeof msg.token === 'string' && msg.token.length >= 8) {
      arm(msg.token, msg.ttlMs);
    } else if (msg.type === 'DISARM_EXPORT') {
      if (!active || !msg.token || active.token === msg.token) {
        disarm();
      }
    }
  });
})();
