'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');

const Inv = require('../extension/lib/iinvision-dom.js');
const XlsxWriter = require('../extension/lib/xlsx-writer.js');
const XlsxReader = require('../extension/lib/xlsx-reader.js');
const Core = require('../extension/lib/core.js');

function makeNode({
  tagName = 'DIV',
  id = '',
  className = '',
  attrs = {},
  text = '',
  visible = true,
  children = [],
  parentElement = null,
} = {}) {
  const classSet = new Set(className.split(/\s+/).filter(Boolean));
  const node = {
    tagName,
    id,
    className,
    value: '',
    hidden: !visible,
    style: visible ? {} : { display: 'none' },
    innerText: text,
    textContent: text,
    children,
    parentElement,
    classList: {
      contains: (c) => classSet.has(c),
    },
    getAttribute(k) {
      if (k === 'id') return id || null;
      if (k === 'class') return className || null;
      return Object.prototype.hasOwnProperty.call(attrs, k) ? attrs[k] : null;
    },
    getBoundingClientRect() {
      return visible ? { left: 10, top: 20, width: 120, height: 32 } : { left: 0, top: 0, width: 0, height: 0 };
    },
    querySelector: () => null,
    querySelectorAll: () => [],
    closest: () => null,
  };
  for (const ch of children) ch.parentElement = node;
  return node;
}

test('normalizeProjectInput limpia espacios, prefijos y valida rangos de proyecto', () => {
  assert.equal(Inv.normalizeProjectInput('1195581'), '1195581');
  assert.equal(Inv.normalizeProjectInput('  #1200733  '), '1200733');
  assert.equal(Inv.normalizeProjectInput('Proyecto 1185184 cerrado'), '1185184');
  assert.equal(Inv.normalizeProjectInput('123'), '');
  assert.equal(Inv.normalizeProjectInput('sin numero'), '');
  assert.equal(Inv.normalizeProjectInput(''), '');
});

test('parsePagerTotal interpreta paginadores de Kendo en inglés y español', () => {
  assert.deepEqual(Inv.parsePagerTotal('1 - 50 of 316 items'), { start: 1, end: 50, total: 316 });
  assert.deepEqual(Inv.parsePagerTotal('1 - 50 de 316 elementos'), { start: 1, end: 50, total: 316 });
  assert.deepEqual(Inv.parsePagerTotal('1 - 50 of 1,240 items'), { start: 1, end: 50, total: 1240 });
  assert.deepEqual(Inv.parsePagerTotal('No items to display'), { start: 0, end: 0, total: 0 });
  assert.equal(Inv.parsePagerTotal(''), null);
});

test('isLoginPage detecta pantallas de login pero nunca da falso positivo en /Item con grid', () => {
  assert.equal(Inv.isLoginPage(null, 'https://iinvision.epcglobalsolutions.com/Account/Login'), true);
  assert.equal(Inv.isLoginPage(null, 'https://login.microsoftonline.com/common/oauth2'), true);

  const pwdDoc = {
    location: { href: 'https://iinvision.epcglobalsolutions.com/' },
    querySelector: (sel) => (sel.includes('password') ? makeNode({ tagName: 'INPUT' }) : null),
  };
  assert.equal(Inv.isLoginPage(pwdDoc), true);

  const itemDoc = {
    location: { href: 'https://iinvision.epcglobalsolutions.com/Item' },
    querySelector: (sel) => (sel.includes('#ItemSearch_Grid') ? makeNode({ id: 'ItemSearch_Grid' }) : null),
  };
  assert.equal(Inv.isLoginPage(itemDoc), false);
});

test('Selectores de iinvision localizan #Projects, Buscar en, checkbox, menú Excel y snapshot real', () => {
  const projectsTa = makeNode({ tagName: 'TEXTAREA', id: 'k-uuid-1', className: 'k-input-inner' });
  const btnSearch = makeNode({
    tagName: 'BUTTON',
    className: 'primary-light k-button',
    attrs: { title: 'Buscar en', kendobutton: '' },
    text: 'Buscar en',
  });
  const btnReset = makeNode({
    tagName: 'BUTTON',
    className: 'k-button',
    attrs: { title: 'Restablecer', kendobutton: '' },
    text: 'Restablecer',
  });
  const chkAll = makeNode({ tagName: 'INPUT', attrs: { type: 'checkbox' }, className: 'k-checkbox' });
  const tdChk = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '0' }, text: '' });
  const tdUnique = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '1', kendogridcell: '' }, text: '11955810003' });
  const tdProj = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '2', kendogridcell: '' }, text: '1195581' });
  const row1 = makeNode({ tagName: 'TR', children: [tdChk, tdUnique, tdProj] });
  row1.querySelectorAll = (sel) => (sel === 'td' ? [tdChk, tdUnique, tdProj] : []);
  row1.querySelector = (sel) => {
    if (sel.includes('column-index="1"')) return tdUnique;
    if (sel.includes('column-index="2"')) return tdProj;
    return null;
  };

  const pagerInfo = makeNode({ className: 'k-pager-info', text: '1 - 50 of 316 items' });
  const grid = makeNode({ tagName: 'KENDO-GRID', id: 'ItemSearch_Grid', className: 'k-grid' });
  grid.querySelector = (sel) => {
    if (sel.includes('k-pager-info')) return pagerInfo;
    if (sel.includes('checkbox')) return chkAll;
    return null;
  };
  grid.querySelectorAll = (sel) => {
    if (sel === 'tbody tr') return [row1];
    return [];
  };

  const excelLi = makeNode({
    tagName: 'LI',
    className: 'k-item k-menu-item k-last',
    attrs: { role: 'menuitem', 'aria-label': 'Excel' },
    text: 'Excel',
  });

  const doc = {
    location: { href: 'https://iinvision.epcglobalsolutions.com/Item' },
    querySelector: (sel) => {
      if (sel.includes('kendo-textarea#Projects')) return projectsTa;
      if (sel.includes('#ItemSearch_Grid')) return grid;
      if (sel.includes('aria-label="Excel"')) return excelLi;
      return null;
    },
    querySelectorAll: (sel) => {
      if (sel.includes('button')) return [btnReset, btnSearch];
      if (sel.includes('menuitem')) return [excelLi];
      return [];
    },
  };

  assert.equal(Inv.findProjectsTextarea(doc), projectsTa);
  assert.equal(Inv.findSearchButton(doc), btnSearch);
  assert.equal(Inv.findSelectAllCheckbox(doc), chkAll);
  assert.equal(Inv.findContextMenuTargetCell(doc), tdUnique);
  assert.equal(Inv.findExcelMenuItem(doc), excelLi);

  const snap = Inv.getGridSnapshot(doc);
  assert.equal(snap.hasGrid, true);
  assert.equal(snap.loading, false);
  assert.equal(snap.totalItems, 316);
  assert.equal(snap.rowCount, 1);
  assert.equal(snap.firstUnique, '11955810003');
  assert.equal(snap.firstProject, '1195581');
  assert.equal(Inv.snapshotMatchesProject(snap, '1195581', 'before'), true);
  assert.equal(Inv.snapshotMatchesProject(snap, '9999999', 'before'), false);
});

test('isExcelDownloadCandidate acepta el data URL exacto de Kendo e ignora enlaces externos', () => {
  assert.equal(
    Inv.isExcelDownloadCandidate(
      'Items 30/12/2026, 15:08:37.xlsx',
      'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,UEsDBBQ='
    ),
    true
  );
  assert.equal(Inv.isExcelDownloadCandidate('Items.xlsx', 'blob:https://iinvision.epcglobalsolutions.com/abc'), true);
  assert.equal(Inv.isExcelDownloadCandidate('report.pdf', 'data:application/pdf;base64,JVBERi0='), false);
  assert.equal(Inv.isExcelDownloadCandidate('Items.xlsx', 'https://iinvision.epcglobalsolutions.com/Item'), false);
});

test('Pipeline completo: .xlsx -> data URL base64 -> dataUrlToUint8Array -> parseXlsx -> normalizeIinvisionRows', async () => {
  const rawRows = [
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Usuario de auditoría', 'Modelo'],
    ['11955810001', '1195581', 'PC - Notebook', 'Grade C', 'Dario Gonzales', 'LATITUDE 3420'],
    ['11955810002', '1195581', 'PC - Notebook', 'Grade D', 'Luis Angel Espinoza Quispe', 'THINKPAD L14'],
    ['11955810003', '1195581', 'BOS', '', '', 'CHARGER'],
  ];

  const xlsxBytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: ['PC - Notebook'],
    showAuditors: false,
  });

  const dataUrl =
    'data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,' +
    Buffer.from(xlsxBytes).toString('base64');

  const decoded = Inv.dataUrlToUint8Array(dataUrl);
  assert.equal(decoded.length, xlsxBytes.length);

  const parsed = await XlsxReader.parseXlsx(decoded.buffer);
  const ds = Core.normalizeIinvisionRows(parsed.rows);
  assert.equal(ds.primaryProject, '1195581');
  assert.equal(ds.items.length, 3);
  assert.equal(ds.items.filter((i) => i.requiresEvidence).length, 2);
});

test('looksLikeUniqueInsteadOfProject distingue un Unique de 11 dígitos de un número de proyecto', () => {
  assert.equal(Inv.looksLikeUniqueInsteadOfProject('11955810003'), true);
  assert.equal(Inv.looksLikeUniqueInsteadOfProject('1195581'), false);
  assert.equal(Inv.looksLikeUniqueInsteadOfProject('abc'), false);
});

test('getGridSnapshot soporta vistas personalizadas con columnas reordenadas u ocultas', () => {
  const th0 = makeNode({ tagName: 'TH', attrs: { role: 'columnheader', 'aria-colindex': '1' }, text: '' });
  const th1 = makeNode({ tagName: 'TH', attrs: { role: 'columnheader', 'aria-colindex': '2' }, text: 'Modelo' });
  const th2 = makeNode({ tagName: 'TH', attrs: { role: 'columnheader', 'aria-colindex': '3' }, text: 'Serial #' });
  const th3 = makeNode({ tagName: 'TH', attrs: { role: 'columnheader', 'aria-colindex': '4' }, text: 'Unique #' });
  const th4 = makeNode({ tagName: 'TH', attrs: { role: 'columnheader', 'aria-colindex': '5' }, text: 'Project #' });

  const td0 = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '0' }, text: '' });
  const td1 = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '1' }, text: 'LATITUDE 5420' });
  const td2 = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '2' }, text: 'ABC1234' });
  const td3 = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '3' }, text: '11948260015' });
  const td4 = makeNode({ tagName: 'TD', attrs: { 'data-kendo-grid-column-index': '4' }, text: '1194826' });
  const row = makeNode({ tagName: 'TR', children: [td0, td1, td2, td3, td4] });
  row.querySelectorAll = (sel) => (sel === 'td' ? [td0, td1, td2, td3, td4] : []);
  row.querySelector = (sel) => {
    if (sel.includes('column-index="3"')) return td3;
    if (sel.includes('column-index="4"')) return td4;
    return null;
  };

  const pagerInfo = makeNode({ className: 'k-pager-info', text: '1 - 50 of 120 items' });
  const grid = makeNode({ tagName: 'KENDO-GRID', id: 'ItemSearch_Grid', className: 'k-grid' });
  grid.querySelector = (sel) => (sel.includes('k-pager-info') ? pagerInfo : null);
  grid.querySelectorAll = (sel) => {
    if (sel.includes('thead th')) return [th0, th1, th2, th3, th4];
    if (sel === 'tbody tr') return [row];
    return [];
  };

  const doc = { querySelector: (sel) => (sel.includes('#ItemSearch_Grid') ? grid : null) };
  const snap = Inv.getGridSnapshot(doc);
  assert.equal(snap.firstUnique, '11948260015');
  assert.equal(snap.firstProject, '1194826');
  assert.equal(Inv.snapshotMatchesProject(snap, '1194826', 'before'), true);
});

test('isMenuItemDisabled detecta opción Excel deshabilitada en Kendo y findSiblingBatchTextareas excluye #Projects', () => {
  const enabledLi = makeNode({ tagName: 'LI', className: 'k-item k-menu-item', attrs: { role: 'menuitem' } });
  const disabledByClass = makeNode({ tagName: 'LI', className: 'k-item k-disabled', attrs: { role: 'menuitem' } });
  const disabledByAria = makeNode({ tagName: 'LI', className: 'k-item', attrs: { 'aria-disabled': 'true' } });
  assert.equal(Inv.isMenuItemDisabled(enabledLi), false);
  assert.equal(Inv.isMenuItemDisabled(disabledByClass), true);
  assert.equal(Inv.isMenuItemDisabled(disabledByAria), true);
  assert.equal(Inv.isMenuItemDisabled(null), true);

  const projTa = makeNode({ tagName: 'TEXTAREA', id: 'proj' });
  const serialTa = makeNode({ tagName: 'TEXTAREA', id: 'ser' });
  const doc = {
    querySelector: (sel) => (sel.includes('#Serials') ? serialTa : null),
  };
  const siblings = Inv.findSiblingBatchTextareas(doc, projTa);
  assert.deepEqual(siblings, [serialTa]);
});

test('parseXlsx tolera etiquetas <sheet></sheet> y <Relationship></Relationship> no autocerradas', async () => {
  const rawRows = [
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor'],
    ['11955810001', '1195581', 'PC - Notebook', 'Grade C', 'Dario Gonzales'],
  ];
  const xlsxBytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: ['PC - Notebook'],
    showAuditors: false,
  });
  // Verificar que el roundtrip paralelo lee correctamente todas las hojas
  const parsed = await XlsxReader.parseXlsx(xlsxBytes);
  assert.equal(parsed.sheetNames.length, 2);
  assert.equal(parsed.sheetName, 'TAB2');
  assert.equal(parsed.rows.length, 2);
});

