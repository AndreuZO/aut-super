// Helpers puros de DOM y utilidades para la automatización de iinvision (/Item).
// 0 llamadas de red, soporte bilingüe (ES/EN), 100% testeable en Node.js.
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.AutSuperIinvisionDom = api;
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const IINVISION_ITEM_SEARCH_URL = 'https://iinvision.epcglobalsolutions.com/Item';

  const PROJECT_LABEL_RE = /n[uú]mero\(s\)\s+de\s+proyecto|n[uú]meros?\s+de\s+proyecto|project\s+number/i;
  const SEARCH_BTN_RE = /^(buscar en|buscar|search)$/i;
  const BATCH_HDR_RE = /selecci[oó]n de lotes|batch\s+selection/i;
  const NO_RECORDS_RE = /no\s+records|no\s+items\s+to\s+display|no\s+hay\s+registros|sin\s+registros|0\s+items|0\s+elementos/i;
  const PAGER_TOTAL_RE = /(\d[\d,.]*)\s*[-–]\s*(\d[\d,.]*)\s+(?:of|de)\s+(\d[\d,.]*)/i;
  const EXCEL_EXT_RE = /\.(xlsx|xls|csv)$/i;
  const EXCEL_MIME_RE = /spreadsheetml\.sheet|vnd\.ms-excel|text\/csv/i;

  /**
   * Limpia y valida un número de proyecto ingresado por el supervisor (ej. "1195581", " #1195581 ").
   * @param {string} raw
   * @returns {string} Número limpio (5-9 dígitos) o '' si es inválido.
   */
  function normalizeProjectInput(raw) {
    const cleaned = String(raw == null ? '' : raw).trim().replace(/^#/, '').trim();
    if (/^\d{5,9}$/.test(cleaned)) return cleaned;
    const m = /\b(\d{5,9})\b/.exec(cleaned);
    return m ? m[1] : '';
  }

  function isElementVisible(el) {
    if (!el) return false;
    if (el.hidden) return false;
    if (el.getAttribute && el.getAttribute('aria-hidden') === 'true') return false;
    const style = el.style || {};
    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') return false;
    if (typeof el.getBoundingClientRect === 'function') {
      const rect = el.getBoundingClientRect();
      if (rect && rect.width === 0 && rect.height === 0) return false;
    }
    return true;
  }

  /**
   * Detecta si iinvision redirigió a una pantalla de inicio de sesión.
   * @param {Document} doc
   * @param {string} [href]
   * @returns {boolean}
   */
  function isLoginPage(doc, href) {
    const urlStr = String(href || (doc && doc.location && doc.location.href) || '').toLowerCase();
    if (/\/(login|signin|sign-in|account\/login|auth)\b/.test(urlStr)) return true;
    if (/login\.microsoftonline\.com/.test(urlStr)) return true;
    if (!doc) return false;
    const hasSearchUi = Boolean(
      doc.querySelector('#ItemSearch_Grid, kendo-textarea#Projects, #Projects textarea')
    );
    if (hasSearchUi) return false;
    const pwd = doc.querySelector('input[type="password"]');
    return Boolean(pwd && isElementVisible(pwd));
  }

  /**
   * Localiza el <textarea> de "Número(s) de proyecto" / "Project Number(s)" en iinvision /Item.
   * @param {Document} doc
   * @returns {HTMLTextAreaElement|null}
   */
  function findProjectsTextarea(doc) {
    if (!doc) return null;
    const byId = doc.querySelector('kendo-textarea#Projects textarea, #Projects textarea, textarea#Projects');
    if (byId) return byId;

    const all = [...doc.querySelectorAll('textarea')];
    for (const ta of all) {
      const kta = ta.closest ? ta.closest('kendo-textarea') : null;
      if (kta && /^projects?$/i.test(kta.id || '')) return ta;
      const box = (kta && kta.parentElement) || ta.parentElement;
      const txt = ((box && (box.innerText || box.textContent)) || '').trim();
      if (PROJECT_LABEL_RE.test(txt)) return ta;
    }
    return null;
  }

  /**
   * Localiza el botón para expandir el panel lateral izquierdo (si estuviera colapsado).
   * @param {Document} doc
   * @returns {HTMLElement|null}
   */
  function findSidebarToggleButton(doc) {
    if (!doc) return null;
    const buttons = [...doc.querySelectorAll('button')];
    for (const btn of buttons) {
      if (!isElementVisible(btn)) continue;
      const hasBars = Boolean(btn.querySelector && btn.querySelector('[data-icon="bars"], .fa-bars, .k-i-menu'));
      if (hasBars) return btn;
    }
    return null;
  }

  /**
   * Localiza la cabecera del acordeón "SELECCIÓN DE LOTES" / "BATCH SELECTION".
   * @param {Document} doc
   * @returns {HTMLElement|null}
   */
  function findBatchSectionHeader(doc) {
    if (!doc) return null;
    const candidates = [...doc.querySelectorAll('button, [role="button"], .k-expander-header, .card-header, div, span')];
    for (const el of candidates) {
      if (!el.children || el.children.length > 3) continue;
      const txt = (el.innerText || el.textContent || '').trim();
      if (txt.length <= 40 && BATCH_HDR_RE.test(txt) && isElementVisible(el)) {
        return el;
      }
    }
    return null;
  }

  /**
   * Localiza el botón principal "Buscar en" / "Search".
   * @param {Document} doc
   * @returns {HTMLButtonElement|null}
   */
  function findSearchButton(doc) {
    if (!doc) return null;
    const candidates = [...doc.querySelectorAll('button[kendobutton], button')];
    let fallback = null;
    for (const btn of candidates) {
      if (!isElementVisible(btn)) continue;
      const title = (btn.getAttribute('title') || '').trim();
      const text = (btn.innerText || btn.textContent || '').trim();
      if (SEARCH_BTN_RE.test(title) || SEARCH_BTN_RE.test(text)) {
        if ((btn.className || '').includes('primary-light')) return btn;
        if (!fallback) fallback = btn;
      }
    }
    return fallback;
  }

  /**
   * Localiza el componente principal Kendo Grid de resultados (#ItemSearch_Grid).
   * @param {Document} doc
   * @returns {HTMLElement|null}
   */
  function findGrid(doc) {
    if (!doc) return null;
    return doc.querySelector('#ItemSearch_Grid, kendo-grid, .k-grid');
  }

  /**
   * Determina si el grid de iinvision está cargando resultados actualmente.
   * @param {Document} doc
   * @param {HTMLElement|null} [grid]
   * @returns {boolean}
   */
  function isGridLoading(doc, grid) {
    if (!doc) return false;
    const scope = grid || findGrid(doc) || doc;
    const loaders = scope.querySelectorAll(
      '.k-loading-mask, .k-i-loading, .k-loading-image, .k-busy, [aria-busy="true"], .ngx-spinner-overlay'
    );
    for (const node of loaders) {
      if (isElementVisible(node)) return true;
    }
    return false;
  }

  /**
   * Parsea el texto del paginador de Kendo Grid (ej. "1 - 50 of 316 items" o "1 - 50 de 316 elementos").
   * @param {string} text
   * @returns {{ start: number, end: number, total: number }|null}
   */
  function parsePagerTotal(text) {
    const raw = String(text || '').trim();
    if (!raw) return null;
    const m = PAGER_TOTAL_RE.exec(raw);
    if (m) {
      const num = (s) => parseInt(String(s).replace(/[,.]/g, ''), 10) || 0;
      return { start: num(m[1]), end: num(m[2]), total: num(m[3]) };
    }
    if (NO_RECORDS_RE.test(raw)) {
      return { start: 0, end: 0, total: 0 };
    }
    return null;
  }

  /**
   * Obtiene una instantánea ligera del estado actual de #ItemSearch_Grid.
   * @param {Document} doc
   */
  function getGridSnapshot(doc) {
    const grid = findGrid(doc);
    if (!grid) {
      return {
        hasGrid: false,
        loading: false,
        pagerText: '',
        totalItems: 0,
        noRecords: false,
        rowCount: 0,
        firstUnique: '',
        firstProject: '',
        signature: 'no-grid',
      };
    }

    const loading = isGridLoading(doc, grid);
    const pagerEl = grid.querySelector('.k-pager-info, kendo-pager-info');
    const pagerText = ((pagerEl && (pagerEl.innerText || pagerEl.textContent)) || '').trim();
    const parsedPager = parsePagerTotal(pagerText);

    const noRecRow = grid.querySelector('tbody tr.k-grid-norecords');
    const allRows = [...grid.querySelectorAll('tbody tr')];
    const dataRows = allRows.filter(
      (tr) => !tr.classList.contains('k-grid-norecords') && tr.querySelectorAll('td').length >= 2
    );

    let firstUnique = '';
    let firstProject = '';
    if (dataRows.length > 0) {
      const cells = [...dataRows[0].querySelectorAll('td')];
      const uCell = dataRows[0].querySelector('td[data-kendo-grid-column-index="1"]') || cells[1];
      const pCell = dataRows[0].querySelector('td[data-kendo-grid-column-index="2"]') || cells[2];
      firstUnique = ((uCell && (uCell.innerText || uCell.textContent)) || '').trim();
      firstProject = ((pCell && (pCell.innerText || pCell.textContent)) || '').trim();
    }

    const noRecords =
      Boolean(noRecRow && isElementVisible(noRecRow)) ||
      (dataRows.length === 0 && parsedPager != null && parsedPager.total === 0) ||
      (dataRows.length === 0 && NO_RECORDS_RE.test(pagerText));

    const totalItems = parsedPager ? parsedPager.total : dataRows.length;
    const signature = `${pagerText}|${dataRows.length}|${firstUnique}|${firstProject}|${noRecords ? 'empty' : 'rows'}`;

    return {
      hasGrid: true,
      loading,
      pagerText,
      totalItems,
      noRecords,
      rowCount: dataRows.length,
      firstUnique,
      firstProject,
      signature,
    };
  }

  /**
   * Comprueba si el grid ya muestra resultados válidos para el proyecto buscado.
   * @param {ReturnType<typeof getGridSnapshot>} snap
   * @param {string} projectId
   * @param {string} [beforeSignature]
   * @returns {boolean}
   */
  function snapshotMatchesProject(snap, projectId, beforeSignature) {
    if (!snap || !snap.hasGrid || snap.loading || snap.rowCount === 0) return false;
    const pid = String(projectId || '').trim();
    if (!pid) return snap.signature !== beforeSignature;
    if (snap.firstProject === pid) return true;
    if (snap.firstUnique && snap.firstUnique.startsWith(pid)) return true;
    if (beforeSignature && snap.signature !== beforeSignature && !snap.firstProject) return true;
    return false;
  }

  /**
   * Localiza el checkbox "Seleccionar todo" al costado de la columna "Único".
   * @param {Document} doc
   * @returns {HTMLInputElement|null}
   */
  function findSelectAllCheckbox(doc) {
    const grid = findGrid(doc);
    if (!grid) return null;
    return grid.querySelector('thead input[type="checkbox"], th input[type="checkbox"], .k-grid-header input[type="checkbox"]');
  }

  /**
   * Localiza una celda de datos de la primera fila para disparar el menú contextual.
   * @param {Document} doc
   * @returns {HTMLElement|null}
   */
  function findContextMenuTargetCell(doc) {
    const grid = findGrid(doc);
    if (!grid) return null;
    const row = [...grid.querySelectorAll('tbody tr')].find(
      (tr) => !tr.classList.contains('k-grid-norecords') && tr.querySelectorAll('td').length >= 2
    );
    if (!row) return null;
    return (
      row.querySelector('td[kendogridcell][data-kendo-grid-column-index="1"]') ||
      row.querySelector('td[data-kendo-grid-column-index="1"]') ||
      row.querySelectorAll('td')[1] ||
      row.querySelector('td')
    );
  }

  /**
   * Localiza la opción "Excel" dentro del menú contextual abierto de Kendo.
   * @param {Document} doc
   * @returns {HTMLElement|null}
   */
  function findExcelMenuItem(doc) {
    if (!doc) return null;
    const direct = doc.querySelector('ul.k-context-menu li[role="menuitem"][aria-label="Excel"], li[role="menuitem"][aria-label="Excel"]');
    if (direct && isElementVisible(direct)) return direct;

    const menuItems = [...doc.querySelectorAll('ul.k-context-menu li[role="menuitem"], [role="menu"] [role="menuitem"]')];
    for (const item of menuItems) {
      if (!isElementVisible(item)) continue;
      const aria = (item.getAttribute('aria-label') || '').trim();
      const text = (item.innerText || item.textContent || '').trim();
      const hasExcelIcon = Boolean(item.querySelector && item.querySelector('.k-svg-i-file-excel, [class*="file-excel"]'));
      if (/^excel$/i.test(aria) || /^excel$/i.test(text) || hasExcelIcon) {
        return item;
      }
    }
    return null;
  }

  /**
   * Escribe un valor en un <textarea> o <input> de Angular/Kendo disparando sus eventos reactivos.
   * @param {HTMLTextAreaElement|HTMLInputElement} inputEl
   * @param {string} value
   */
  function setInputValue(inputEl, value) {
    if (!inputEl) return;
    const str = String(value == null ? '' : value);
    const proto =
      inputEl.tagName === 'TEXTAREA' && typeof HTMLTextAreaElement !== 'undefined'
        ? HTMLTextAreaElement.prototype
        : typeof HTMLInputElement !== 'undefined'
          ? HTMLInputElement.prototype
          : null;
    const desc = proto ? Object.getOwnPropertyDescriptor(proto, 'value') : null;
    if (desc && typeof desc.set === 'function') {
      desc.set.call(inputEl, str);
    } else {
      inputEl.value = str;
    }
    if (typeof Event === 'function') {
      inputEl.dispatchEvent(new Event('focus', { bubbles: true }));
      if (typeof InputEvent === 'function') {
        inputEl.dispatchEvent(new InputEvent('input', { bubbles: true, data: str, inputType: 'insertText' }));
      } else {
        inputEl.dispatchEvent(new Event('input', { bubbles: true }));
      }
      inputEl.dispatchEvent(new Event('change', { bubbles: true }));
      inputEl.dispatchEvent(new Event('blur', { bubbles: true }));
    }
  }

  /**
   * Valida si un enlace <a> disparado corresponde a una exportación Excel de iinvision.
   * @param {string} downloadName
   * @param {string} href
   * @returns {boolean}
   */
  function isExcelDownloadCandidate(downloadName, href) {
    const dl = String(downloadName || '').trim();
    const h = String(href || '').trim();
    if (!h) return false;
    if (!h.startsWith('data:') && !h.startsWith('blob:')) return false;
    if (EXCEL_EXT_RE.test(dl)) return true;
    if (EXCEL_MIME_RE.test(h.slice(0, 120))) return true;
    return false;
  }

  /**
   * Decodifica un data URL base64 a Uint8Array de forma 100% síncrona y sin llamadas de red (0 fetch).
   * @param {string} dataUrl
   * @returns {Uint8Array}
   */
  function dataUrlToUint8Array(dataUrl) {
    const str = String(dataUrl || '');
    const commaIdx = str.indexOf(',');
    if (commaIdx < 0) {
      throw new Error('El archivo Excel capturado está vacío o tiene formato inválido.');
    }
    const meta = str.slice(0, commaIdx);
    const body = str.slice(commaIdx + 1);
    if (!/;base64/i.test(meta)) {
      const decoded = decodeURIComponent(body);
      const out = new Uint8Array(decoded.length);
      for (let i = 0; i < decoded.length; i++) out[i] = decoded.charCodeAt(i) & 0xff;
      return out;
    }

    if (typeof atob === 'function') {
      const bin = atob(body);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) {
        bytes[i] = bin.charCodeAt(i);
      }
      return bytes;
    }
    if (typeof Buffer !== 'undefined') {
      const buf = Buffer.from(body, 'base64');
      return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    }
    throw new Error('No hay decodificador base64 disponible en este entorno.');
  }

  return {
    IINVISION_ITEM_SEARCH_URL,
    normalizeProjectInput,
    isLoginPage,
    findProjectsTextarea,
    findSidebarToggleButton,
    findBatchSectionHeader,
    findSearchButton,
    findGrid,
    isGridLoading,
    parsePagerTotal,
    getGridSnapshot,
    snapshotMatchesProject,
    findSelectAllCheckbox,
    findContextMenuTargetCell,
    findExcelMenuItem,
    setInputValue,
    isExcelDownloadCandidate,
    dataUrlToUint8Array,
  };
});
