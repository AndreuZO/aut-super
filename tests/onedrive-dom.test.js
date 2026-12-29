'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Dom = require('../extension/lib/onedrive-dom.js');

/**
 * Crea un nodo mock minimalista compatible con los selectores de onedrive-dom.js.
 */
function makeMockRow({ autoId, rowIndex, checkboxLabel, filenameText, editorText, modifiedText, iconHtml, fullText }) {
  const map = {
    '[data-automationid="selection-checkbox"]': checkboxLabel != null ? { getAttribute: (k) => (k === 'aria-label' ? checkboxLabel : null) } : null,
    '[data-automationid="field-LinkFilename"], [role="rowheader"]': filenameText != null ? { innerText: filenameText } : null,
    '[data-automationid="textWrapper"]': filenameText != null ? { innerText: filenameText } : null,
    '[data-automationid="field-Editor"], [data-automationid="field-ModifiedBy"], [data-automationid="field-Author"]':
      editorText != null ? { innerText: editorText } : null,
    '[data-automationid="field-Modified"]': modifiedText != null ? { innerText: modifiedText } : null,
    '[data-automationid="field-DocIcon"]': iconHtml != null ? { innerHTML: iconHtml } : null,
  };
  return {
    innerText: fullText || filenameText || '',
    getAttribute(k) {
      if (k === 'data-automationid') return autoId;
      if (k === 'aria-rowindex') return rowIndex;
      return null;
    },
    querySelector(sel) {
      if (sel.startsWith('[data-automationid="field-CustomEditor"]')) {
        return editorText != null ? { innerText: editorText } : null;
      }
      return map[sel] || null;
    },
  };
}

test('parseAuthorFromMetaText extrae el nombre completo sin tamaño ni fecha (ES/EN)', () => {
  assert.equal(
    Dom.parseAuthorFromMetaText('12007330001 Keyboard - Major Wear.JPEG\nModificado por Dario Gonzales677 KB'),
    'Dario Gonzales'
  );
  assert.equal(
    Dom.parseAuthorFromMetaText('12007330008 Display - Major Keyboard Impressions.jpg\nModificado por Luis Angel Espinoza Quispe66,6 KB'),
    'Luis Angel Espinoza Quispe'
  );
  assert.equal(
    Dom.parseAuthorFromMetaText('12007330015 video.mp4\nModified by Andreu Jesus Zapata Oscco 14.2 MB'),
    'Andreu Jesus Zapata Oscco'
  );
});

test('extractRowFromElement ignora row-header y extrae vista compacta real de SharePoint', () => {
  const header = makeMockRow({ autoId: 'row-header', rowIndex: '1', checkboxLabel: 'Seleccionar todas las filas' });
  assert.equal(Dom.extractRowFromElement(header), null);

  const compact = makeMockRow({
    autoId: 'row-41284',
    rowIndex: '3',
    checkboxLabel: '12007330008 Display - Major Keyboard Impressions.jpg',
    filenameText: '12007330008 Display - Major Keyboard Impressions.jpg\nModificado por Luis Angel Espinoza Quispe66,6 KB',
    modifiedText: 'hace 6 horas',
    iconHtml: '<i data-icon-name="photo"></i>',
  });

  const out = Dom.extractRowFromElement(compact);
  assert.deepEqual(out, {
    rowId: 'row-41284',
    name: '12007330008 Display - Major Keyboard Impressions.jpg',
    uploader: 'Luis Angel Espinoza Quispe',
    isFolder: false,
    modifiedText: 'hace 6 horas',
  });
});

test('extractRowFromElement extrae vista ancha con columna Editor y detecta subcarpetas', () => {
  const wide = makeMockRow({
    autoId: 'row-50001',
    rowIndex: '2',
    checkboxLabel: '11948270117 Case - Cracked.mp4',
    filenameText: '11948270117 Case - Cracked.mp4',
    editorText: 'Josselyn Raquel Gutierrez Hurtado',
    modifiedText: '10 de diciembre',
  });
  const out = Dom.extractRowFromElement(wide, 'field-CustomEditor');
  assert.equal(out.name, '11948270117 Case - Cracked.mp4');
  assert.equal(out.uploader, 'Josselyn Raquel Gutierrez Hurtado');
  assert.equal(out.isFolder, false);

  const folder = makeMockRow({
    autoId: 'row-50002',
    rowIndex: '3',
    checkboxLabel: '1200733',
    filenameText: '1200733',
    editorText: 'Dario Gonzales',
    iconHtml: '<svg class="folderIcon"></svg>',
    fullText: '1200733 15 elementos Dario Gonzales',
  });
  const folderOut = Dom.extractRowFromElement(folder);
  assert.equal(folderOut.isFolder, true);
});
