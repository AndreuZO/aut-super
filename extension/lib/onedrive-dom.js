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
   * Indica si la página muestra explícitamente el mensaje de carpeta vacía de SharePoint/OneDrive.
   * @param {Document} doc
   * @returns {boolean}
   */
  function hasExplicitEmptyMessage(doc) {
    const bodyText = (doc.body && (doc.body.innerText || doc.body.textContent) || '').toLowerCase();
    return /esta carpeta est[aá] vac[ií]a|this folder is empty|no hay elementos|no items to show|no hay nada aqu[ií]/i.test(bodyText);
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
    if (hasExplicitEmptyMessage(doc)) {
      return 'empty';
    }
    if (
      /no se encontr[oó]|item might not exist|elemento puede que no exista|\berror\s*404\b|\b404\s+(?:not\s+found|file\s+not\s+found)|something went wrong|algo sali[oó] mal|no tienes acceso|access denied|sorry,\s+something\s+went\s+wrong/i.test(bodyText)
    ) {
      return 'not_found';
    }
    return 'empty';
  }

  /**
   * Detecta si SharePoint muestra un indicador de carga de más filas.
   * @param {Document|Element} doc
   * @returns {boolean}
   */
  function isGridLoadingMore(doc) {
    return Boolean(
      doc.querySelector &&
      doc.querySelector('.ms-Spinner, [role="progressbar"], [aria-busy="true"], [data-automationid="loadingSpinner"]')
    );
  }

  /**
   * Envía señales reales de scroll (scroll + wheel + scrollIntoView en última fila)
   * para despertar el cargador paginado de SharePoint (lotes de 30 elementos).
   * @param {Element} scroller
   * @param {Document} doc
   */
  function nudgeScroller(scroller, doc) {
    try {
      scroller.dispatchEvent(new Event('scroll', { bubbles: false }));
    } catch (_) {
      // ignore en entornos mock
    }
    try {
      if (typeof WheelEvent === 'function') {
        scroller.dispatchEvent(new WheelEvent('wheel', { deltaY: 360, bubbles: true, cancelable: true }));
      }
    } catch (_) {
      // ignore
    }
    try {
      const rows = doc.querySelectorAll('[role="row"][data-automationid^="row-"]:not([data-automationid="row-header"])');
      const last = rows && rows.length ? rows[rows.length - 1] : null;
      if (last && typeof last.scrollIntoView === 'function') {
        last.scrollIntoView({ block: 'end' });
      }
    } catch (_) {
      // ignore
    }
  }

  /**
   * Motor de escaneo virtualizado para SharePoint Spartan Grid (soporta 30, 100, 168, 500+ archivos).
   * - Usa paso conservador (55% del viewport) para no saltar filas en el medio.
   * - Detecta cuando Chrome congela rAF/IntersectionObserver en pestaña oculta (límite exacto de 30 filas)
   *   e invoca `onNeedWake()` para activar brevemente la pestaña y cargar todos los lotes restantes.
   * @param {object} opts
   * @param {Document} opts.doc
   * @param {(ms: number) => Promise<void>} opts.sleep
   * @param {() => Promise<boolean>} [opts.onNeedWake]
   * @param {(info: { count: number, pct: number, waking?: boolean }) => void} [opts.onProgress]
   * @param {boolean} [opts.isAuto]
   * @param {number} [opts.stepDelayMs]
   * @param {number} [opts.bottomDelayMs]
   */
  async function scanVirtualizedGrid(opts) {
    const doc = opts.doc;
    const sleep = opts.sleep;
    const onProgress = opts.onProgress;
    const onNeedWake = opts.onNeedWake;
    const isAuto = Boolean(opts.isAuto);
    const stepDelayMs = opts.stepDelayMs != null ? opts.stepDelayMs : 220;
    const bottomDelayMs = opts.bottomDelayMs != null ? opts.bottomDelayMs : 500;

    const collected = new Map();
    let maxRowIndex = 0;

    const harvest = () => {
      const before = collected.size;
      const rows = collectVisibleRows(doc);
      for (const row of rows) {
        const prev = collected.get(row.rowId);
        if (!prev || (!prev.uploader && row.uploader)) {
          collected.set(row.rowId, row);
        }
      }
      const rowEls = doc.querySelectorAll('[role="row"][aria-rowindex]');
      for (const el of rowEls) {
        const idx = parseInt(el.getAttribute('aria-rowindex') || '0', 10);
        if (idx > maxRowIndex) maxRowIndex = idx;
      }
      return collected.size - before;
    };

    harvest();
    let wokeUp = false;

    const tryWakeIfHidden = async () => {
      if (wokeUp || !isAuto || !onNeedWake || !doc.hidden) return false;
      wokeUp = true;
      if (onProgress) onProgress({ count: collected.size, pct: 35, waking: true });
      const ok = await onNeedWake();
      if (ok) {
        await sleep(Math.max(stepDelayMs, 550));
        harvest();
      }
      return Boolean(ok);
    };

    const bounceBottom = async (targetScroller, maxTop) => {
      if (maxTop <= 0) return;
      targetScroller.scrollTop = Math.max(0, maxTop - 160);
      nudgeScroller(targetScroller, doc);
      await sleep(Math.min(140, stepDelayMs));
      targetScroller.scrollTop = maxTop;
      nudgeScroller(targetScroller, doc);
    };

    let scroller = findScrollContainer(doc);

    // Si estamos en pestaña oculta y ya hay >= 25 elementos (lote inicial de 30 de SharePoint)
    // o el contenedor aún no tiene layout (clientHeight === 0), despertar para que Chrome habilite rAF/IntersectionObserver.
    if (doc.hidden && (collected.size >= 25 || !scroller || (scroller.clientHeight || 0) === 0)) {
      await tryWakeIfHidden();
      scroller = findScrollContainer(doc);
    }

    if (!scroller) {
      harvest();
      if (onProgress) onProgress({ count: collected.size, pct: 100 });
      return { folderState: collected.size > 0 ? 'ok' : 'empty', items: [...collected.values()], wokeUp, maxRowIndex };
    }

    const originalTop = scroller.scrollTop || 0;
    scroller.scrollTop = 0;
    nudgeScroller(scroller, doc);
    await sleep(stepDelayMs);
    harvest();

    const maxSteps = 800;
    let bottomStablePasses = 0;
    let lastScrollHeight = scroller.scrollHeight || 0;

    for (let step = 0; step < maxSteps; step++) {
      // Refrescar referencia al scroller por si SharePoint re-renderizó el contenedor tras despertar
      const freshScroller = findScrollContainer(doc);
      if (freshScroller) scroller = freshScroller;

      const curScrollHeight = scroller.scrollHeight || 0;
      const clientH = scroller.clientHeight || 0;
      if (curScrollHeight > lastScrollHeight + 4) {
        lastScrollHeight = curScrollHeight;
        bottomStablePasses = 0;
      }

      const maxTop = Math.max(0, curScrollHeight - clientH);
      const pct = maxTop > 0 ? Math.min(96, Math.round(((scroller.scrollTop || 0) / maxTop) * 100)) : 96;
      if (onProgress) onProgress({ count: collected.size, pct });

      const atBottom = maxTop === 0 || (scroller.scrollTop || 0) >= maxTop - 2;
      if (atBottom) {
        // Si llegamos al final con >= 25 archivos y la pestaña sigue oculta, despertar para cargar lote 2+
        if (doc.hidden && !wokeUp && collected.size >= 25) {
          const woke = await tryWakeIfHidden();
          if (woke) {
            const refreshed = findScrollContainer(doc);
            if (refreshed) scroller = refreshed;
            const wokeMaxTop = Math.max(0, (scroller.scrollHeight || 0) - (scroller.clientHeight || 0));
            await bounceBottom(scroller, wokeMaxTop);
            bottomStablePasses = 0;
            continue;
          }
        }

        // Si parece detenido en múltiplo de 30 (ej. 30, 60, 90...), rebotar ligeramente para re-disparar IntersectionObserver
        if (bottomStablePasses === 2 && collected.size > 0 && collected.size % 30 === 0) {
          await bounceBottom(scroller, maxTop);
        } else {
          nudgeScroller(scroller, doc);
        }

        await sleep(bottomDelayMs);
        const added = harvest();
        const grew = (scroller.scrollHeight || 0) > curScrollHeight + 4;
        const loading = isGridLoadingMore(doc);

        if (added > 0 || grew || loading) {
          lastScrollHeight = Math.max(lastScrollHeight, scroller.scrollHeight || 0);
          bottomStablePasses = 0;
          continue;
        }

        bottomStablePasses++;
        // Si el conteo es múltiplo exacto de 30 (ej. 30, 60, 90, 120, 150), dar margen extra (~4.5s) para carga lenta de SharePoint
        const requiredPasses = collected.size > 0 && collected.size % 30 === 0 ? 9 : 4;
        if (bottomStablePasses >= requiredPasses) break;
        continue;
      }

      // Paso conservador (55% del viewport) para garantizar solapamiento y 0 filas saltadas
      const jump = Math.max(160, Math.floor((clientH || 360) * 0.55));
      scroller.scrollTop = Math.min(maxTop, (scroller.scrollTop || 0) + jump);
      nudgeScroller(scroller, doc);
      await sleep(stepDelayMs);
      harvest();
    }

    try {
      scroller.scrollTop = originalTop;
    } catch (_) {
      // ignore
    }
    if (onProgress) onProgress({ count: collected.size, pct: 100 });

    return {
      folderState: collected.size > 0 ? 'ok' : 'empty',
      items: [...collected.values()],
      wokeUp,
      maxRowIndex,
    };
  }

  return {
    parseAuthorFromMetaText,
    parseNameFromCellText,
    findScrollContainer,
    extractRowFromElement,
    collectVisibleRows,
    hasExplicitEmptyMessage,
    detectFolderState,
    isGridLoadingMore,
    scanVirtualizedGrid,
  };
});
