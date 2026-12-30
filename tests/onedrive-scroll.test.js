'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Dom = require('../extension/lib/onedrive-dom.js');
const Core = require('../extension/lib/core.js');

const fastSleep = () => Promise.resolve();

/**
 * Simulador realista del Spartan Grid virtualizado de SharePoint/OneDrive:
 * - Carga en lotes de 30 elementos (pageSize = 30).
 * - Solo monta en el DOM las filas dentro de la ventana visible (React virtualization), desmontando las anteriores.
 * - Mientras `doc.hidden === true`, congela la paginación (simula rAF/IntersectionObserver pausados por Chrome).
 * - Soporta simular `clientHeight = 0` mientras está oculto y retraso/spinner al cargar el siguiente lote.
 */
function createMockSharePointGrid({
  totalItems,
  pageSize = 30,
  rowHeight = 56,
  viewportHeight = 440,
  startHidden = true,
  zeroClientHeightWhileHidden = false,
  batchDelayNudges = 0,
  projectId = '1195581',
}) {
  const allItems = Array.from({ length: totalItems }, (_, i) => {
    const unique = `${projectId}${String(i + 1).padStart(4, '0')}`;
    const uploader = i % 2 === 0 ? 'Luis Angel Espinoza Quispe' : 'Dario Gonzales';
    return {
      rowId: `row-${50000 + i}`,
      rowIndex: String(i + 2),
      name: `${unique} Keyboard - Major Wear.jpg`,
      uploader,
    };
  });

  let loadedCount = Math.min(pageSize, totalItems);
  let pendingBatchDelay = 0;
  let loadingSpinner = false;

  function makeRowElement(item) {
    const checkbox = {
      getAttribute: (k) => (k === 'aria-label' ? item.name : null),
    };
    const nameCell = {
      innerText: `${item.name}\nModificado por ${item.uploader}142 KB`,
      textContent: `${item.name}\nModificado por ${item.uploader}142 KB`,
    };
    return {
      getAttribute: (k) => {
        if (k === 'data-automationid') return item.rowId;
        if (k === 'aria-rowindex') return item.rowIndex;
        return null;
      },
      innerText: nameCell.innerText,
      textContent: nameCell.textContent,
      scrollIntoView: () => {},
      querySelector: (sel) => {
        if (sel.includes('selection-checkbox')) return checkbox;
        if (sel.includes('field-LinkFilename') || sel.includes('textWrapper')) return nameCell;
        return null;
      },
    };
  }

  const scroller = {
    scrollTop: 0,
    get clientHeight() {
      if (doc.hidden && zeroClientHeightWhileHidden) return 0;
      return viewportHeight;
    },
    get scrollHeight() {
      return loadedCount * rowHeight + 48;
    },
    getAttribute: (k) => (k === 'data-is-scrollable' ? 'true' : k === 'data-automationid' ? 'spgrid' : null),
    dispatchEvent: () => {
      // Mientras la pestaña está oculta, Chrome congela rAF/IntersectionObserver y SharePoint NO carga el lote 2+
      if (doc.hidden) return;
      const maxTop = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
      if (scroller.scrollTop >= maxTop - rowHeight * 2 && loadedCount < totalItems) {
        if (pendingBatchDelay < batchDelayNudges) {
          pendingBatchDelay++;
          loadingSpinner = true;
        } else {
          pendingBatchDelay = 0;
          loadingSpinner = false;
          loadedCount = Math.min(totalItems, loadedCount + pageSize);
        }
      }
    },
  };

  function getVisibleRowElements() {
    const ch = scroller.clientHeight || viewportHeight;
    const overscan = 2;
    const startIdx = Math.max(0, Math.floor(scroller.scrollTop / rowHeight) - overscan);
    const endIdx = Math.min(loadedCount, Math.ceil((scroller.scrollTop + ch) / rowHeight) + overscan);
    const els = [];
    for (let i = startIdx; i < endIdx; i++) {
      els.push(makeRowElement(allItems[i]));
    }
    return els;
  }

  const doc = {
    hidden: startHidden,
    body: { innerText: '', textContent: '' },
    querySelector: (sel) => {
      if (sel.includes('spgrid') || sel.includes('odspSpartanList')) return scroller;
      if (sel.includes('ms-Spinner') || sel.includes('progressbar')) return loadingSpinner ? {} : null;
      return null;
    },
    querySelectorAll: (sel) => {
      if (sel.includes('columnheader')) return [];
      if (sel.includes('role="row"')) return getVisibleRowElements();
      return [];
    },
  };

  return { doc, scroller, allItems };
}

test('Escaneo de carpeta grande (168 archivos tipo proyecto 1195581) despierta pestaña oculta y recolecta 168/168 sin perder ninguno', async () => {
  const sim = createMockSharePointGrid({
    totalItems: 168,
    startHidden: true,
    projectId: '1195581',
  });

  let wakeCalls = 0;
  const progressLog = [];

  const result = await Dom.scanVirtualizedGrid({
    doc: sim.doc,
    sleep: fastSleep,
    isAuto: true,
    stepDelayMs: 0,
    bottomDelayMs: 0,
    onProgress: (p) => progressLog.push(p),
    onNeedWake: async () => {
      wakeCalls++;
      sim.doc.hidden = false;
      return true;
    },
  });

  assert.equal(result.folderState, 'ok');
  assert.equal(wakeCalls, 1, 'Debe despertar exactamente una vez la pestaña congelada');
  assert.equal(result.wokeUp, true);
  assert.equal(result.items.length, 168, 'Debe recolectar los 168 archivos completos, nunca truncar en 30');

  const names = new Set(result.items.map((x) => x.name));
  assert.equal(names.size, 168, 'No debe haber duplicados ni saltos en los 168 nombres');
  assert.ok(progressLog.some((p) => p.waking === true), 'Debe reportar fase waking al tablero');

  // Validar conciliación completa contra 168 equipos Grado C/D
  const excelItems = sim.allItems.map((it, i) => ({
    unique: `1195581${String(i + 1).padStart(4, '0')}`,
    project: '1195581',
    productType: 'Notebook',
    model: 'Latitude 5420',
    serial: `SN${i + 1}`,
    grade: i % 3 === 0 ? 'Grade D' : 'Grade C',
    auditor: it.uploader,
    isExcluded: false,
    requiresEvidence: true,
  }));

  const rec = Core.reconcileEvidence(excelItems, result.items, { projectId: '1195581' });
  assert.equal(rec.summary.totalRequired, 168);
  assert.equal(rec.summary.coveredCount, 168);
  assert.equal(rec.summary.missingCount, 0);
  assert.equal(rec.summary.completionPct, 100);
});

test('Carpeta pequeña (15 archivos) se escanea 100% silenciosa en segundo plano sin despertar la pestaña', async () => {
  const sim = createMockSharePointGrid({
    totalItems: 15,
    startHidden: true,
    projectId: '1200733',
  });

  let wakeCalls = 0;
  const result = await Dom.scanVirtualizedGrid({
    doc: sim.doc,
    sleep: fastSleep,
    isAuto: true,
    stepDelayMs: 0,
    bottomDelayMs: 0,
    onNeedWake: async () => {
      wakeCalls++;
      sim.doc.hidden = false;
      return true;
    },
  });

  assert.equal(result.folderState, 'ok');
  assert.equal(result.items.length, 15);
  assert.equal(wakeCalls, 0, 'Carpetas pequeñas (<25 archivos) no deben cambiar de pestaña');
  assert.equal(result.wokeUp, false);
});

test('Carpeta con múltiplo exacto de 30 (60 archivos) y red lenta con spinner recolecta 60/60 sin cortarse en 30', async () => {
  const sim = createMockSharePointGrid({
    totalItems: 60,
    startHidden: true,
    batchDelayNudges: 3,
    projectId: '1195582',
  });

  const result = await Dom.scanVirtualizedGrid({
    doc: sim.doc,
    sleep: fastSleep,
    isAuto: true,
    stepDelayMs: 0,
    bottomDelayMs: 0,
    onNeedWake: async () => {
      sim.doc.hidden = false;
      return true;
    },
  });

  assert.equal(result.folderState, 'ok');
  assert.equal(result.items.length, 60);
  assert.equal(new Set(result.items.map((x) => x.rowId)).size, 60);
});

test('Pestaña oculta con clientHeight === 0 despierta antes de scrollear y recolecta los 75 archivos', async () => {
  const sim = createMockSharePointGrid({
    totalItems: 75,
    startHidden: true,
    zeroClientHeightWhileHidden: true,
    projectId: '1195583',
  });

  let wakeCalls = 0;
  const result = await Dom.scanVirtualizedGrid({
    doc: sim.doc,
    sleep: fastSleep,
    isAuto: true,
    stepDelayMs: 0,
    bottomDelayMs: 0,
    onNeedWake: async () => {
      wakeCalls++;
      sim.doc.hidden = false;
      return true;
    },
  });

  assert.equal(wakeCalls, 1);
  assert.equal(result.items.length, 75);
});
