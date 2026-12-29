'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Core = require('../extension/lib/core.js');

const SAMPLE_ROWS_ES = [
  ['Único', 'Proyecto', 'Estado', 'Tipo de producto', 'Modelo', 'Condición', 'Estado auditado', 'Auditor', 'Daño(s)', 'Cliente', 'Ubicación Nombre'],
  ['12007330001', '1200733', 'Ready to Transfer', 'PC - Notebook', 'LATITUDE 5420', 'Grade C', 'Grade C', 'Dario Gonzales', 'Keyboard - Major Wear', 'CSI PERU', 'CLIENTE DEMO'],
  ['12007330002', '1200733', 'Ready to Transfer', 'PC - Notebook', 'LATITUDE 5420', 'Grade B', 'Grade B', 'Dario Gonzales', '', 'CSI PERU', 'CLIENTE DEMO'],
  ['12007330008', '1200733', 'Ready to Transfer', 'PC - Notebook', 'LATITUDE 5420', 'Grade C', 'Grade C', 'Luis Angel Espinoza Quispe', 'Display - Major Keyboard Impressions', 'CSI PERU', 'CLIENTE DEMO'],
  ['12007330015', '1200733', 'Ready to Transfer', 'PC - Notebook', 'THINKPAD T14', 'Grade D', 'Grade D', 'Andreu Zapata Oscco', 'Case - Cracked', 'CSI PERU', 'CLIENTE DEMO'],
  ['12007330019', '1200733', 'Ready to Transfer', 'PC - Notebook', 'THINKPAD T14', 'Grade C', 'Grade C', 'Luis Angel Espinoza Quispe', 'Case - Dent', 'CSI PERU', 'CLIENTE DEMO'],
  ['12007330034', '1200733', 'Received', 'AC Adapter', 'ADAPTER 65W', '', '', '', '', 'CSI PERU', 'CLIENTE DEMO'],
];

test('normalizeIinvisionRows detecta idioma español, grados C/D auditados y equipos sin auditar', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  assert.equal(ds.language, 'es');
  assert.equal(ds.primaryProject, '1200733');
  assert.equal(ds.items.length, 6);
  assert.equal(ds.items.filter((i) => i.requiresEvidence).length, 4);
  assert.equal(ds.items.filter((i) => !i.isAudited).length, 1);
});

test('buildPivotTable genera estructura Proyecto -> Grado -> Auditor y filtra por Tipo de producto', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  const full = Core.buildPivotTable(ds.items);
  assert.equal(full.grandTotal, 6);
  assert.equal(full.projects[0].project, '1200733');
  assert.deepEqual(
    full.projects[0].grades.map((g) => [g.grade, g.total]),
    [['Grade B', 1], ['Grade C', 3], ['Grade D', 1], ['(Sin grado)', 1]]
  );

  const onlyNotebooks = Core.buildPivotTable(ds.items, { productTypes: ['PC - Notebook'] });
  assert.equal(onlyNotebooks.grandTotal, 5);
  assert.deepEqual(
    onlyNotebooks.projects[0].grades.map((g) => [g.grade, g.total]),
    [['Grade B', 1], ['Grade C', 3], ['Grade D', 1]]
  );
});

test('buildProjectFolderUrl y extractProjectIdFromUrl construyen y leen la carpeta exacta de SharePoint', () => {
  const url = Core.buildProjectFolderUrl(Core.DEFAULT_ONEDRIVE_BASE_URL, '1200733');
  assert.ok(url.includes('FOTOS%20DE%20AUDITORIA%2F1200733') || url.includes('FOTOS+DE+AUDITORIA%2F1200733'));
  assert.equal(Core.extractProjectIdFromUrl(url), '1200733');
  assert.equal(Core.extractProjectIdFromUrl(Core.DEFAULT_ONEDRIVE_BASE_URL), null);
});

test('namesMatch tolera segundos nombres, tildes y truncamiento leve del apellido', () => {
  assert.equal(Core.namesMatch('Andreu Zapata Oscco', 'Andreu Jesus Zapata Oscco'), true);
  assert.equal(Core.namesMatch('Luis Angel Espinoza Quispe', 'Luis Angel Espinoza Q'), true);
  assert.equal(Core.namesMatch('Dario Gonzales', 'Darío Gonzáles'), true);
  assert.equal(Core.namesMatch('Dario Gonzales', 'Luis Angel Espinoza Quispe'), false);
});

test('reconcileEvidence agrupa múltiples fotos/videos por Unique, avisa otro usuario y alerta faltantes', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  const onedriveEntries = [
    // 12007330001: 2 fotos + 1 video del mismo Unique -> cuenta como 1 cubierto OK
    { name: '12007330001 Keyboard - Major Wear.JPEG', uploader: 'Dario Gonzales', isFolder: false },
    { name: '12007330001 Keyboard 2.jpg', uploader: 'Dario Gonzales', isFolder: false },
    { name: '12007330001 prueba.mp4', uploader: 'Dario Gonzales', isFolder: false },
    // 12007330008: subido por otra persona (Dario en vez de Luis Angel) -> cubierto con aviso
    { name: '12007330008 Display - Major Keyboard Impressions.jpg', uploader: 'Dario Gonzales', isFolder: false },
    // 12007330015: subido por Andreu Jesus Zapata Oscco (coincide con Andreu Zapata Oscco) -> OK
    { name: '12007330015 Case - Cracked.jpg', uploader: 'Andreu Jesus Zapata Oscco', isFolder: false },
    // 12007330002: es Grade B en el Excel -> aparece como extra
    { name: '12007330002 foto extra.jpg', uploader: 'Dario Gonzales', isFolder: false },
    // Archivo sin Unique de 11 dígitos
    { name: 'IMG_9981.jpg', uploader: 'Dario Gonzales', isFolder: false },
    // Subcarpeta inesperada
    { name: 'Fotos aparte', uploader: 'Luis Angel Espinoza Quispe', isFolder: true },
  ];

  const rec = Core.reconcileEvidence(ds.items, onedriveEntries, { projectId: '1200733' });
  assert.equal(rec.summary.totalRequired, 4);
  assert.equal(rec.summary.coveredCount, 3);
  assert.equal(rec.summary.okCount, 2);
  assert.equal(rec.summary.otherUploaderCount, 1);
  assert.equal(rec.summary.missingCount, 1);
  assert.equal(rec.missing[0].unique, '12007330019');
  assert.equal(rec.missing[0].auditor, 'Luis Angel Espinoza Quispe');

  const multi = rec.ok.find((r) => r.unique === '12007330001');
  assert.equal(multi.fileCount, 3);
  assert.equal(multi.photoCount, 2);
  assert.equal(multi.videoCount, 1);

  assert.equal(rec.extraInOneDrive.length, 1);
  assert.equal(rec.extraInOneDrive[0].unique, '12007330002');
  assert.equal(rec.unnamedFiles.length, 1);
  assert.equal(rec.subfolders.length, 1);
  assert.equal(rec.unauditedItems.length, 1);

  const msg = Core.buildTeamsAlertMessage(rec);
  assert.ok(msg.includes('12007330019'));
  assert.ok(msg.includes('Luis Angel Espinoza Quispe'));

  const csv = Core.buildReportCsv(rec);
  assert.ok(csv.includes('FALTA EVIDENCIA'));
  assert.ok(csv.includes('OK (Subido por otro usuario)'));
});
