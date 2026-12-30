'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../extension/lib/core.js');
const Dom = require('../extension/lib/onedrive-dom.js');
const XlsxReader = require('../extension/lib/xlsx-reader.js');
const XlsxWriter = require('../extension/lib/xlsx-writer.js');

test('namesMatch NO confunde personas distintas que comparten dos nombres de pila (caso Perú)', () => {
  assert.equal(Core.namesMatch('Luis Angel Espinoza Quispe', 'Luis Angel Perez Gomez'), false);
  assert.equal(Core.namesMatch('Juan Carlos Torres Silva', 'Juan Carlos Rojas Diaz'), false);
  // Sí deben coincidir: segundo nombre omitido, tildes, truncamiento leve de apellido
  assert.equal(Core.namesMatch('Andreu Zapata Oscco', 'Andreu Jesus Zapata Oscco'), true);
  assert.equal(Core.namesMatch('Luis Angel Espinoza Quispe', 'Luis Angel Espinoza Q'), true);
  assert.equal(Core.namesMatch('Josselyn Raquel Gutierrez Hurtado', 'Josselyn Gutierrez'), true);
});

test('normalizeUnique y extractUniqueFromFilename soportan notación científica y Uniques de 10/11/12 dígitos', () => {
  assert.equal(Core.normalizeUnique('1.2007330001e+10'), '12007330001');
  assert.equal(Core.normalizeUnique('12007330001.0'), '12007330001');
  assert.equal(Core.extractUniqueFromFilename('20261230_12007330008_foto1.jpg', '1200733'), '12007330008');
  // Proyecto de 6 dígitos -> Unique de 10 dígitos
  assert.equal(Core.extractUniqueFromFilename('IMG_9851840012.mp4', '985184'), '9851840012');
});

test('detectFolderState NO da falso positivo not_found cuando el proyecto o archivo contiene "404"', () => {
  const makeDoc = (text) => ({
    body: { innerText: text },
    querySelectorAll: () => [],
  });
  assert.equal(Dom.detectFolderState(makeDoc('FOTOS DE AUDITORIA > 1204045 · Cargando…')), 'empty');
  assert.equal(Dom.detectFolderState(makeDoc('EBUF040456 · 404 KB')), 'empty');
  assert.equal(Dom.detectFolderState(makeDoc('Error 404: No se encontró el elemento')), 'not_found');
  assert.equal(Dom.detectFolderState(makeDoc('Sorry, something went wrong')), 'not_found');
  assert.equal(Dom.detectFolderState(makeDoc('This folder is empty')), 'empty');
});

test('parseAuthorFromMetaText limpia fechas relativas en ES/EN y preserva apellidos compuestos', () => {
  assert.equal(Dom.parseAuthorFromMetaText('archivo.jpg\nModificado por Dario Gonzales hace una hora'), 'Dario Gonzales');
  assert.equal(Dom.parseAuthorFromMetaText('archivo.jpg\nModificado por Juan de la Cruz 120 KB'), 'Juan de la Cruz');
  assert.equal(Dom.parseAuthorFromMetaText('archivo.jpg\nModified by Maria del Pilar a minute ago'), 'Maria del Pilar');
});

test('extractRowFromElement resiste editorAutoId con caracteres especiales sin lanzar SyntaxError', () => {
  const fakeRow = {
    innerText: '12007330001.jpg',
    getAttribute: (k) => (k === 'data-automationid' ? 'row-1' : '2'),
    querySelector: (sel) => {
      if (sel.includes('"bad')) throw new SyntaxError('invalid selector');
      if (sel === '[data-automationid="selection-checkbox"]') return { getAttribute: () => '12007330001.jpg' };
      return null;
    },
  };
  const out = Dom.extractRowFromElement(fakeRow, 'bad"]selector');
  assert.equal(out.name, '12007330001.jpg');
});

test('parseXlsx detecta archivos .xls antiguos o protegidos con contraseña con mensaje claro', async () => {
  // Firma OLE2: D0 CF 11 E0 A1 B1 1A E1
  const fakeOldXls = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  await assert.rejects(() => XlsxReader.parseXlsx(fakeOldXls), /antiguo|contraseña/i);
});

test('reconcileEvidence maneja proyecto con 0 equipos Grado C/D y proyecto solo BOS', () => {
  const onlyAB = Core.normalizeIinvisionRows([
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor'],
    ['12009000001', '1200900', 'PC - Notebook', 'Grade A', 'Dario Gonzales'],
    ['12009000002', '1200900', 'PC - Notebook', 'Grade B', 'Dario Gonzales'],
  ]);
  const rec = Core.reconcileEvidence(onlyAB.items, []);
  assert.equal(rec.summary.totalRequired, 0);
  assert.equal(rec.summary.missingCount, 0);
  assert.equal(rec.summary.completionPct, 100);

  const onlyBos = Core.normalizeIinvisionRows([
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor'],
    ['12009010001', '1200901', 'BOS', 'Grade E', 'Dario Gonzales'],
  ]);
  const piv = Core.buildPivotTable(onlyBos.items, { includeExcluded: true });
  assert.equal(piv.grandTotal, 1);
});

test('createProjectWorkbook maneja CSV mínimo sin Condición, caracteres de control XML y encabezados duplicados', async () => {
  const rawRows = [
    ['Único', 'Proyecto', 'Auditor', 'Auditor', ''],
    ['12009990001', '1200999', 'Dario\x07 & <Team>', 'Extra', 'Valor'],
    ['12009990002', '1200999', 'Andreu "A"', 'Extra 2', 'Valor 2'],
  ];
  const bytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: null,
    showAuditors: false,
  });
  const parsed = await XlsxReader.parseXlsx(bytes);
  assert.deepEqual(parsed.sheetNames, ['TAB 1', 'TAB2']);
  assert.equal(parsed.sheets['TAB2'][0][3], 'Auditor (2)');
  assert.equal(parsed.sheets['TAB2'][0][4], 'Columna 5');
  assert.equal(parsed.sheets['TAB2'][1][2], 'Dario & <Team>');
});

test('Prueba de estrés: genera y relee libro Excel con 1,200 equipos y 30 columnas sin errores', async () => {
  const headers = ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor'];
  for (let c = 5; c < 30; c++) headers.push(`Campo ${c}`);
  const grades = ['Grade A', 'Grade B', 'Grade C', 'Grade D'];
  const auditors = ['Andreu Zapata Oscco', 'Dario Gonzales', 'Josselyn Raquel Gutierrez Hurtado', 'Luis Angel Espinoza Quispe'];

  const rawRows = [headers];
  for (let i = 1; i <= 1200; i++) {
    const row = [
      String(12099990000 + i),
      '1209999',
      i % 25 === 0 ? 'BOS' : 'PC - Notebook',
      grades[i % grades.length],
      auditors[i % auditors.length],
    ];
    for (let c = 5; c < 30; c++) row.push(`Val-${i}-${c}`);
    rawRows.push(row);
  }

  const t0 = Date.now();
  const bytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: ['PC - Notebook'],
    showAuditors: false,
  });
  const elapsed = Date.now() - t0;
  assert.ok(elapsed < 5000, `Generación lenta: ${elapsed}ms`);

  const parsed = await XlsxReader.parseXlsx(bytes);
  assert.equal(parsed.sheets['TAB2'].length, 1201);
  // 1200 - 48 BOS = 1152 PC - Notebook
  const totalRow = parsed.sheets['TAB 1'][parsed.sheets['TAB 1'].length - 1];
  assert.deepEqual(totalRow, ['Total general', '1152']);
});
