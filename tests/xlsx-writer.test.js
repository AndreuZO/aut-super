'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const XlsxReader = require('../extension/lib/xlsx-reader.js');
const XlsxWriter = require('../extension/lib/xlsx-writer.js');
const Core = require('../extension/lib/core.js');

test('indexToColRef convierte índices a letras Excel correctamente', () => {
  assert.equal(XlsxWriter.indexToColRef(0), 'A');
  assert.equal(XlsxWriter.indexToColRef(25), 'Z');
  assert.equal(XlsxWriter.indexToColRef(26), 'AA');
  assert.equal(XlsxWriter.indexToColRef(92), 'CO');
});

test('crc32 calcula el checksum IEEE 802.3 estándar', () => {
  const bytes = new TextEncoder().encode('123456789');
  assert.equal(XlsxWriter.crc32(bytes), 0xcbf43926);
});

test('createProjectWorkbook genera un .xlsx válido con hojas TAB 1 y TAB2 legibles ida y vuelta', async () => {
  const rawRows = [
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor', 'Daño(s)'],
    ['11851840001', '1185184', 'PC - Notebook', 'Grade B', 'Dario Gonzales', ''],
    ['11851840002', '1185184', 'PC - Notebook', 'Grade C', 'Andreu Zapata Oscco', 'Display & Keyboard <Wear>'],
    ['11851840003', '1185184', 'BOS', 'Grade E', 'Andreu Zapata Oscco', ''],
  ];

  const ds = Core.normalizeIinvisionRows(rawRows);
  const pivot = Core.buildPivotTable(ds.items);

  const bytes = await XlsxWriter.createProjectWorkbook({
    pivot,
    rawRows,
    showAuditors: false,
    filterLabel: 'PC - Notebook',
  });

  assert.ok(bytes instanceof Uint8Array);
  assert.ok(bytes.byteLength > 500);

  // Releer el .xlsx recién generado con nuestro lector
  const parsed = await XlsxReader.parseXlsx(bytes);
  assert.deepEqual(parsed.sheetNames, ['TAB 1', 'TAB2']);
  assert.equal(parsed.sheetName, 'TAB2'); // detecta automáticamente la hoja de datos

  const tab1 = parsed.sheets['TAB 1'];
  assert.deepEqual(tab1[0], ['Tipo de producto', 'PC - Notebook']);
  assert.deepEqual(tab1[1], ['Etiquetas de fila', 'Cuenta de Único']);
  assert.deepEqual(tab1[2], ['1185184', '2']);
  assert.deepEqual(tab1[3], ['Grade B', '1']);
  assert.deepEqual(tab1[4], ['Grade C', '1']);
  assert.deepEqual(tab1[5], ['Total general', '2']);

  const tab2 = parsed.sheets['TAB2'];
  assert.equal(tab2.length, rawRows.length);
  assert.deepEqual(tab2[0], rawRows[0]);
  assert.equal(tab2[2][0], '11851840002');
  assert.equal(tab2[2][5], 'Display & Keyboard <Wear>');
});
