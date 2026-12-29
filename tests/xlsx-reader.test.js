'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const Xlsx = require('../extension/lib/xlsx-reader.js');

/**
 * Construye un archivo ZIP mínimo válido (almacenado o deflate-raw) en memoria para pruebas sin dependencias.
 * @param {Array<{ name: string, content: string, compress?: boolean }>} files
 * @returns {Uint8Array}
 */
function buildZip(files) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const f of files) {
    const nameBuf = Buffer.from(f.name, 'utf8');
    const rawBuf = Buffer.from(f.content, 'utf8');
    const method = f.compress ? 8 : 0;
    const compBuf = f.compress ? zlib.deflateRawSync(rawBuf) : rawBuf;

    const lfh = Buffer.alloc(30);
    lfh.writeUInt32LE(0x04034b50, 0);
    lfh.writeUInt16LE(20, 4);
    lfh.writeUInt16LE(0, 6);
    lfh.writeUInt16LE(method, 8);
    lfh.writeUInt32LE(compBuf.length, 18);
    lfh.writeUInt32LE(rawBuf.length, 22);
    lfh.writeUInt16LE(nameBuf.length, 26);
    lfh.writeUInt16LE(0, 28);
    localParts.push(lfh, nameBuf, compBuf);

    const cdh = Buffer.alloc(46);
    cdh.writeUInt32LE(0x02014b50, 0);
    cdh.writeUInt16LE(20, 4);
    cdh.writeUInt16LE(20, 6);
    cdh.writeUInt16LE(0, 8);
    cdh.writeUInt16LE(method, 10);
    cdh.writeUInt32LE(compBuf.length, 20);
    cdh.writeUInt32LE(rawBuf.length, 24);
    cdh.writeUInt16LE(nameBuf.length, 28);
    cdh.writeUInt16LE(0, 30);
    cdh.writeUInt16LE(0, 32);
    cdh.writeUInt32LE(offset, 42);
    centralParts.push(cdh, nameBuf);

    offset += lfh.length + nameBuf.length + compBuf.length;
  }

  const cdBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cdBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);

  return new Uint8Array(Buffer.concat([...localParts, cdBuf, eocd]));
}

test('colRefToIndex convierte referencias Excel correctamente', () => {
  assert.equal(Xlsx.colRefToIndex('A1'), 0);
  assert.equal(Xlsx.colRefToIndex('Z99'), 25);
  assert.equal(Xlsx.colRefToIndex('AA2'), 26);
  assert.equal(Xlsx.colRefToIndex('AB10'), 27);
});

test('parseXlsx elige automáticamente la hoja de datos iinvision ignorando Hoja1 dinámica', async () => {
  const zip = buildZip([
    {
      name: 'xl/workbook.xml',
      compress: true,
      content:
        '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
        '<sheet name="Hoja1" sheetId="1" r:id="rId1"/>' +
        '<sheet name="Sheet1" sheetId="2" r:id="rId2"/>' +
        '</sheets></workbook>',
    },
    {
      name: 'xl/_rels/workbook.xml.rels',
      compress: true,
      content:
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/>' +
        '</Relationships>',
    },
    {
      name: 'xl/sharedStrings.xml',
      compress: true,
      content:
        '<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<si><t>Etiquetas de fila</t></si>' +
        '<si><t>Cuenta de Unique #</t></si>' +
        '<si><t>Unique #</t></si>' +
        '<si><t>Project #</t></si>' +
        '<si><t>Condition</t></si>' +
        '<si><t>Auditor</t></si>' +
        '<si><t>Grade C</t></si>' +
        '<si><t>Dario &amp; Team</t></si>' +
        '</sst>',
    },
    {
      name: 'xl/worksheets/sheet1.xml',
      compress: true,
      content:
        '<?xml version="1.0"?><worksheet><sheetData>' +
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>' +
        '<row r="2"><c r="A2" t="inlineStr"><is><t>1200733</t></is></c><c r="B2"><v>1</v></c></row>' +
        '</sheetData></worksheet>',
    },
    {
      name: 'xl/worksheets/sheet2.xml',
      compress: true,
      content:
        '<?xml version="1.0"?><worksheet><sheetData>' +
        '<row r="1"><c r="A1" t="s"><v>2</v></c><c r="B1" t="s"><v>3</v></c><c r="C1" t="s"><v>4</v></c><c r="D1" t="s"><v>5</v></c></row>' +
        '<row r="2"><c r="A2"><v>12007330001</v></c><c r="B2"><v>1200733</v></c><c r="C2" t="s"><v>6</v></c><c r="D2" t="s"><v>7</v></c></row>' +
        '</sheetData></worksheet>',
    },
  ]);

  const parsed = await Xlsx.parseXlsx(zip);
  assert.equal(parsed.sheetName, 'Sheet1');
  assert.equal(parsed.rows.length, 2);
  assert.deepEqual(parsed.rows[0], ['Unique #', 'Project #', 'Condition', 'Auditor']);
  assert.deepEqual(parsed.rows[1], ['12007330001', '1200733', 'Grade C', 'Dario & Team']);
});

test('parseDelimitedText soporta CSV con comillas y BOM', () => {
  const rows = Xlsx.parseDelimitedText('\uFEFFÚnico,Proyecto,Daño(s)\r\n12007330001,1200733,"Keyboard, Display"\r\n');
  assert.equal(rows.length, 2);
  assert.equal(rows[0][0], 'Único');
  assert.equal(rows[1][2], 'Keyboard, Display');
});
