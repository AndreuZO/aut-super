// Extractor de filas del DOM de SharePoint / OneDrive (Spartan Grid: [data-automationid="spgrid"]).
// Funciona tanto en vista ancha (columnas separadas) como en vista compacta/responsiva, en ES e EN.
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.AutSuperOneDriveDom = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const RE_MODIFIED_BY = /(?:modificado\s+por|modified\s+by|creado\s+por|created\s+by)\s+([^\r\n]+)/i;
  const RE_TRAILING_SIZE = /\s*\d+(?:[.,]\d+)?\s*(?:bytes?|kb|mb|gb|tb|elementos?|items?)\s*$/i;
  const RE_TRAILING_DATE = /\s*(?:hace\s+(?:\d+|un[oa]?|unos?)\s+\w+|ahora\s+mismo|ayer|hoy|just\s+now|a\s+few\s+seconds\s+ago|about\s+an?\s+\w+\s+ago|an?\s+\w+\s+ago|yesterday|today|\d{1,2}\s+de\s+[a-záéíóú]+|\d{1,2}\/\d{1,2}\/\d{2,4}).*$/i;
  const RE_FOLDER_SIZE = /\b\d+\s*(?:elementos?|items?)\b/i;
  const RE_HAS_EXTENSION = /\.[a-z0-9]{2,5}$/i;
  const RE_SAFE_AUTO_ID = /^[A-Za-z0-9_-]+$/;

  /**
   * Limpia un texto de autor extraído de la vista compacta (ej. "Modificado por Luis Angel Espinoza Quispe66,6 KB").
   * @param {string} metaText
   * @returns {string}
   */
  function parseAuthorFromMetaText(metaText) {
    const raw = String(metaText || '');
    const m = RE_MODIFIED_BY.exec(raw);
    if (!m) return '';
    let author = m[1]
      .replace(RE_TRAILING_SIZE, '')
      .replace(RE_TRAILING_DATE, '')
      .replace(/\s*[·•|]\s*.*$/, '')
      .trim();
    // Si quedó algún dígito pegado al final por falta de espacio antes del tamaño (ej. "...Quispe66,6 KB")
    author = author.replace(/\d+(?:[.,]\d+)?$/, '').trim();
    return author;
  }

  /**
   * Limpia el texto de una celda de nombre en caso de no existir checkbox aria-label.
   * @param {string} raw
   * @returns {string}
   */
  function parseNameFromCellText(raw) {
    const firstLine = String(raw || '').split(/\r?\n/)[0] || '';
    return firstLine.trim();
  }

  /**
   * Detecta el contenedor con scroll virtualizado de SharePoint/OneDrive.
   * @param {Document|Element} doc
   * @returns {Element|null}
   */
  function findScrollContainer(doc) {
    const direct = doc.querySelector('[data-automationid="spgrid"][data-is-scrollable="true"]')
      || doc.querySelector('[data-automationid="spgrid"]')
      || doc.querySelector('.odspSpartanList');
    if (direct) return direct;

    // Fallback: subir desde la primera fila de datos hasta el ancestro scrollable
    const row = doc.querySelector('[role="row"][data-automationid^="row-"]:not([data-automationid="row-header"])');
    let p = row ? row.parentElement : null;
    while (p && p !== doc.body) {
      if (p.getAttribute('data-is-scrollable') === 'true' || p.scrollHeight > p.clientHeight + 20) {
        return p;
      }
      p = p.parentElement;
    }
    return null;
  }

  /**
   * Detecta dinámicamente el data-automationid de la columna "Modificado por / Modified By"
   * leyendo los encabezados visibles del grid (soporte vista ancha ES/EN).
   * @param {Document|Element} root
   * @returns {string|null}
   */
  function detectEditorColumnAutoId(root) {
    const headers = root.querySelectorAll('[role="columnheader"]');
    for (const h of headers) {
      const label = ((h.innerText || h.textContent || '') + ' ' + (h.getAttribute('title') || '')).trim();
      if (/^(?:modificado\s+por|modified\s+by|creado\s+por|created\s+by)\b/i.test(label)) {
        const aid = h.getAttribute('data-automationid');
        if (aid) return aid;
      }
    }
    return null;
  }

  /**
   * Extrae información normalizada (rowId, name, uploader, isFolder) desde un elemento fila del DOM.
   * @param {Element} rowEl
   * @param {string|null} [editorAutoId]
   * @returns {{ rowId: string, name: string, uploader: string, isFolder: boolean, modifiedText: string }|null}
   */
  function extractRowFromElement(rowEl, editorAutoId) {
    if (!rowEl || typeof rowEl.getAttribute !== 'function') return null;
    const autoId = rowEl.getAttribute('data-automationid') || '';
    const rowIndex = rowEl.getAttribute('aria-rowindex') || '';
    if (autoId === 'row-header' || rowIndex === '1') return null;

    const checkbox = rowEl.querySelector('[data-automationid="selection-checkbox"]');
    const nameCell = rowEl.querySelector('[data-automationid="field-LinkFilename"], [role="rowheader"]');
    const textWrap = rowEl.querySelector('[data-automationid="textWrapper"]');

    const nameFromCheck = checkbox ? (checkbox.getAttribute('aria-label') || '').trim() : '';
    const nameCellText = nameCell ? (nameCell.innerText || nameCell.textContent || '') : '';
    const wrapText = textWrap ? (textWrap.innerText || textWrap.textContent || '') : '';
    const name = nameFromCheck || parseNameFromCellText(nameCellText) || parseNameFromCellText(wrapText);
    if (!name) return null;

    // 1) Vista ancha: columna dedicada "Modificado por" / "Modified By" (detectada dinámicamente o por IDs estándar)
    const safeEditorId = editorAutoId && RE_SAFE_AUTO_ID.test(editorAutoId) ? editorAutoId : null;
    const dynamicCell = safeEditorId ? rowEl.querySelector(`[data-automationid="${safeEditorId}"]`) : null;
    const editorCell = dynamicCell || rowEl.querySelector(
      '[data-automationid="field-Editor"], [data-automationid="field-ModifiedBy"], [data-automationid="field-Author"]'
    );
    let uploader = editorCell ? (editorCell.innerText || editorCell.textContent || '').trim() : '';
    if (uploader) {
      uploader = uploader.split(/\r?\n/)[0].trim();
    }

    // 2) Vista compacta/responsiva: "Modificado por <Nombre>66,6 KB" dentro de field-LinkFilename / textWrapper
    if (!uploader) {
      uploader = parseAuthorFromMetaText(nameCellText) || parseAuthorFromMetaText(wrapText);
    }

    // 3) Fecha de modificación (informativo)
    const modCell = rowEl.querySelector('[data-automationid="field-Modified"]');
    const modifiedText = modCell ? (modCell.innerText || modCell.textContent || '').trim() : '';

    // 4) Detección de subcarpetas (ícono folder o tamaño en "elementos/items" sin extensión)
    const iconCell = rowEl.querySelector('[data-automationid="field-DocIcon"]');
    const iconHtml = iconCell ? (iconCell.innerHTML || '') : '';
    const rowText = (rowEl.innerText || rowEl.textContent || '');
    const isFolder =
      /folder/i.test(iconHtml) ||
      (!RE_HAS_EXTENSION.test(name) && RE_FOLDER_SIZE.test(rowText));

    const rowId = autoId || `row-${rowIndex || name}`;
    return {
      rowId,
      name,
      uploader,
      isFolder,
      modifiedText,
    };
  }

  /**
   * Extrae todas las filas visibles actualmente en el DOM de SharePoint/OneDrive.
   * @param {Document|Element} root
   * @returns {Array<{ rowId: string, name: string, uploader: string, isFolder: boolean, modifiedText: string }>}
   */
  function collectVisibleRows(root) {
    const editorAutoId = detectEditorColumnAutoId(root);
    const nodes = root.querySelectorAll('[role="row"][data-automationid^="row-"]');
    const out = [];
    for (const el of nodes) {
      const rec = extractRowFromElement(el, editorAutoId);
      if (rec) out.push(rec);
    }
    return out;
  }

  /**
   * Detecta si la página actual de OneDrive muestra carpeta vacía o error de ruta inexistente.
   * Evita falsos positivos con números de proyecto o tamaños que contengan "404".
   * @param {Document} doc
   * @returns {'ok'|'empty'|'not_found'}
   */
  function detectFolderState(doc) {
    const visible = collectVisibleRows(doc);
    if (visible.length > 0) return 'ok';
    const bodyText = (doc.body && (doc.body.innerText || doc.body.textContent) || '').toLowerCase();
    if (
      /esta carpeta est[aá] vac[ií]a|this folder is empty|no hay elementos|no items to show|no hay nada aqu[ií]/i.test(bodyText)
    ) {
      return 'empty';
    }
    if (
      /no se encontr[oó]|item might not exist|elemento puede que no exista|\berror\s*404\b|\b404\s+(?:not\s+found|file\s+not\s+found)|something went wrong|algo sali[oó] mal|no tienes acceso|access denied|sorry,\s+something\s+went\s+wrong/i.test(bodyText)
    ) {
      return 'not_found';
    }
    return 'empty';
  }

  return {
    parseAuthorFromMetaText,
    parseNameFromCellText,
    findScrollContainer,
    extractRowFromElement,
    collectVisibleRows,
    detectFolderState,
  };
});
