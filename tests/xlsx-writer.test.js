'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const XlsxReader = require('../extension/lib/xlsx-reader.js');
const XlsxWriter = require('../extension/lib/xlsx-writer.js');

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

test('createProjectWorkbook genera un .xlsx con Tabla Dinámica nativa (TAB 1) y datos completos (TAB2)', async () => {
  const rawRows = [
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor', 'Daño(s)'],
    ['11851840001', '1185184', 'PC - Notebook', 'Grade B', 'Dario Gonzales', ''],
    ['11851840002', '1185184', 'PC - Notebook', 'Grade C', 'Andreu Zapata Oscco', 'Display & Keyboard <Wear>'],
    ['11851840003', '1185184', 'BOS', 'Grade E', 'Andreu Zapata Oscco', ''],
  ];

  const bytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: ['PC - Notebook'],
    showAuditors: false,
  });

  assert.ok(bytes instanceof Uint8Array);
  assert.ok(bytes.byteLength > 1000);

  // Releer el .xlsx generado
  const parsed = await XlsxReader.parseXlsx(bytes);
  assert.deepEqual(parsed.sheetNames, ['TAB 1', 'TAB2']);
  assert.equal(parsed.sheetName, 'TAB2');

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

test('createProjectWorkbook soporta modo expandido con 3 niveles (Proyecto -> Condición -> Auditor)', async () => {
  const rawRows = [
    ['Unique #', 'Project #', 'Product Type', 'Condition', 'Auditor'],
    ['11948270001', '1194827', 'PC - Notebook', 'Grade C', 'Dario Gonzales'],
    ['11948270002', '1194827', 'PC - Notebook', 'Grade C', 'Andreu Zapata Oscco'],
    ['11948270003', '1194827', 'BOS', 'Grade E', 'Andreu Zapata Oscco'],
  ];

  const bytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: ['PC - Notebook'],
    showAuditors: true,
  });

  const parsed = await XlsxReader.parseXlsx(bytes);
  const tab1 = parsed.sheets['TAB 1'];
  assert.deepEqual(tab1[0], ['Product Type', 'PC - Notebook']);
  assert.deepEqual(tab1[1], ['Etiquetas de fila', 'Cuenta de Unique #']);
  assert.deepEqual(tab1[2], ['1194827', '2']);
  assert.deepEqual(tab1[3], ['Grade C', '2']);
  assert.deepEqual(tab1[4], ['Andreu Zapata Oscco', '1']);
  assert.deepEqual(tab1[5], ['Dario Gonzales', '1']);
  assert.deepEqual(tab1[6], ['Total general', '2']);
});

test('createProjectWorkbook incluye siempre Auditor en rowFields con sd="0" colapsado [+] por defecto', async () => {
  const zlib = require('node:zlib');
  const rawRows = [
    ['Único', 'Proyecto', 'Tipo de producto', 'Condición', 'Auditor'],
    ['11948270001', '1194827', 'PC - Notebook', 'Grade C', 'Dario Gonzales'],
    ['11948270002', '1194827', 'PC - Notebook', 'Grade C', 'Andreu Zapata Oscco'],
  ];

  const bytes = await XlsxWriter.createProjectWorkbook({
    rawRows,
    allowedProductTypes: ['PC - Notebook'],
    showAuditors: false,
  });

  // Extraer pivotTable1.xml del ZIP generado y verificar 3 rowFields + sd="0" en Condición
  const buf = Buffer.from(bytes);
  const nameMarker = Buffer.from('xl/pivotTables/pivotTable1.xml');
  const lfhNamePos = buf.indexOf(nameMarker);
  assert.ok(lfhNamePos > 30);
  const lfhStart = lfhNamePos - 30;
  const method = buf.readUInt16LE(lfhStart + 8);
  const compSize = buf.readUInt32LE(lfhStart + 18);
  const extraLen = buf.readUInt16LE(lfhStart + 28);
  const dataStart = lfhNamePos + nameMarker.length + extraLen;
  const rawSlice = buf.subarray(dataStart, dataStart + compSize);
  const xml = (method === 8 ? zlib.inflateRawSync(rawSlice) : rawSlice).toString('utf8');

  assert.ok(xml.includes('<rowFields count="3"><field x="1"/><field x="3"/><field x="4"/></rowFields>'));
  assert.ok(xml.includes('<item sd="0" x="0"/>'));
});
