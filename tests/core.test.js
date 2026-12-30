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
  ['12007330035', '1200733', 'Ready to Transfer', 'BOS', 'BOS BOS', 'Grade C', 'Grade C', 'Andreu Zapata Oscco', '', 'CSI PERU', 'CLIENTE DEMO'],
];

test('isExcludedProductType identifica BOS y accesorios no relevantes sin excluir equipos', () => {
  assert.equal(Core.isExcludedProductType('BOS'), true);
  assert.equal(Core.isExcludedProductType('AC Adapter'), true);
  assert.equal(Core.isExcludedProductType('Power Cord'), true);
  assert.equal(Core.isExcludedProductType('PC - Notebook'), false);
  assert.equal(Core.isExcludedProductType('Desktop'), false);
  assert.equal(Core.isExcludedProductType('Monitor'), false);
});

test('normalizeIinvisionRows detecta idioma español y excluye BOS/accesorios de exigencia C/D', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  assert.equal(ds.language, 'es');
  assert.equal(ds.primaryProject, '1200733');
  assert.equal(ds.items.length, 7);
  // 4 laptops C/D (el BOS con Grade C NO debe exigir evidencia)
  assert.equal(ds.items.filter((i) => i.requiresEvidence).length, 4);
  assert.equal(ds.items.filter((i) => i.isExcluded).length, 2);
});

test('buildPivotTable excluye BOS y accesorios por defecto y permite incluirlos explícitamente', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  const pivot = Core.buildPivotTable(ds.items);
  assert.equal(pivot.grandTotal, 5);
  assert.equal(pivot.excludedCount, 2);
  assert.equal(pivot.projects[0].project, '1200733');
  assert.deepEqual(
    pivot.projects[0].grades.map((g) => [g.grade, g.total]),
    [['Grade B', 1], ['Grade C', 3], ['Grade D', 1]]
  );

  // Si el usuario elige explícitamente incluir BOS
  const withBos = Core.buildPivotTable(ds.items, { productTypes: ['PC - Notebook', 'BOS'] });
  assert.equal(withBos.grandTotal, 6);
});

test('buildPivotEmailHtml genera HTML de portapapeles exacto de Excel (15pt, #4F81BD sin bgcolor, encabezados a la izquierda)', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  const pivot = Core.buildPivotTable(ds.items);
  const html = Core.buildPivotEmailHtml(pivot, { showAuditors: false });
  assert.ok(html.includes('<meta name="ProgId" content="Excel.Sheet">'));
  assert.ok(!html.includes('<html'), 'No debe anidar <html> dentro del fragmento CF_HTML');
  assert.ok(html.includes('height:15.0pt'));
  assert.ok(html.includes('background-color:#4F81BD'));
  assert.ok(html.includes('background-color:#DCE6F1'));
  assert.ok(!html.includes('bgcolor='));
  assert.ok(!html.includes('border:none'), 'No usar border:none para evitar que Outlook inyecte bordes grises #d4d4d4');
  assert.ok(html.includes('Etiquetas de fila'));
  assert.ok(html.includes('Cuenta de Único'));
  assert.ok(html.includes('1200733'));
  assert.ok(html.includes('Total general'));
  assert.ok(!html.includes('Dario Gonzales'));

  // Verificar invariante crítico de Outlook Dark Mode (RoosterJS):
  // Ningún <td> puede llevar la propiedad CSS `color:` (solo `background-color:`), para evitar comparingColor -> #9CC9FF
  const tdTags = [...html.matchAll(/<td\b([^>]*)>/gi)];
  assert.ok(tdTags.length >= 6, 'Debe generar las celdas de encabezado, proyecto, grados y total');
  for (const m of tdTags) {
    const attrs = m[1];
    assert.ok(!/(?:^|[;"'\s])color\s*:/i.test(attrs), `<td> no debe contener color: inline (${attrs})`);
  }

  // Cada celda debe envolver su texto en <span> con fuente Calibri 11pt
  assert.ok(html.includes('<span style="font-family:Calibri,sans-serif;font-size:11.0pt;font-weight:700;color:#FFFFFF;">Etiquetas de fila</span>'));
  assert.ok(html.includes('<span style="font-family:Calibri,sans-serif;font-size:11.0pt;font-weight:700;color:#000000;">Total general</span>'));

  const htmlWithAud = Core.buildPivotEmailHtml(pivot, { showAuditors: true });
  assert.ok(htmlWithAud.includes('Dario Gonzales'));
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

test('reconcileEvidence agrupa múltiples fotos/videos por Unique, excluye BOS, avisa otro usuario y alerta faltantes', () => {
  const ds = Core.normalizeIinvisionRows(SAMPLE_ROWS_ES);
  const onedriveEntries = [
    { name: '12007330001 Keyboard - Major Wear.JPEG', uploader: 'Dario Gonzales', isFolder: false },
    { name: '12007330001 Keyboard 2.jpg', uploader: 'Dario Gonzales', isFolder: false },
    { name: '12007330001 prueba.mp4', uploader: 'Dario Gonzales', isFolder: false },
    { name: '12007330008 Display - Major Keyboard Impressions.jpg', uploader: 'Dario Gonzales', isFolder: false },
    { name: '12007330015 Case - Cracked.jpg', uploader: 'Andreu Jesus Zapata Oscco', isFolder: false },
    { name: '12007330002 foto extra.jpg', uploader: 'Dario Gonzales', isFolder: false },
    { name: 'IMG_9981.jpg', uploader: 'Dario Gonzales', isFolder: false },
    { name: 'Fotos aparte', uploader: 'Luis Angel Espinoza Quispe', isFolder: true },
  ];

  const rec = Core.reconcileEvidence(ds.items, onedriveEntries, { projectId: '1200733' });
  assert.equal(rec.summary.totalRequired, 4);
  assert.equal(rec.summary.coveredCount, 3);
  assert.equal(rec.summary.okCount, 2);
  assert.equal(rec.summary.otherUploaderCount, 1);
  assert.equal(rec.summary.missingCount, 1);
  assert.equal(rec.summary.excludedCount, 2);
  assert.equal(rec.summary.unauditedCount, 0);
  assert.equal(rec.missing[0].unique, '12007330019');
  assert.equal(rec.missing[0].auditor, 'Luis Angel Espinoza Quispe');

  const multi = rec.ok.find((r) => r.unique === '12007330001');
  assert.equal(multi.fileCount, 3);
  assert.equal(multi.photoCount, 2);
  assert.equal(multi.videoCount, 1);

  assert.equal(rec.extraInOneDrive.length, 1);
  assert.equal(rec.extraInOneDrive[0].unique, '12007330002');
  assert.equal(rec.extraInOneDrive[0].categoryLabel, 'Grade B');
  assert.ok(rec.extraInOneDrive[0].iinvisionUrl.includes('12007330002'));
  assert.equal(rec.summary.totalOneDriveUniques, 4);
  assert.equal(rec.summary.multiFileUniqueCount, 1);
  assert.deepEqual(rec.summary.extraByCategory, [{ label: 'Grade B', count: 1 }]);
  assert.equal(rec.unnamedFiles.length, 1);
  assert.equal(rec.subfolders.length, 1);

  const msg = Core.buildTeamsAlertMessage(rec);
  assert.ok(msg.includes('12007330019'));
  assert.ok(msg.includes('Luis Angel Espinoza Quispe'));

  const csv = Core.buildReportCsv(rec);
  assert.ok(csv.includes('FALTA EVIDENCIA'));
  assert.ok(csv.includes('OK (Subido por otro usuario)'));
});

test('reconcileEvidence explica discrepancia de carpeta (ej. 95 en OneDrive = 91 C/D + 4 Grade B)', () => {
  const items = [];
  for (let i = 1; i <= 168; i++) {
    items.push({
      unique: `1195581${String(i).padStart(4, '0')}`,
      project: '1195581',
      productType: 'Notebook',
      grade: i <= 139 ? 'Grade C' : 'Grade D',
      auditor: 'Dario Gonzales',
      isAudited: true,
      isExcluded: false,
      requiresEvidence: true,
    });
  }
  const gradeBExtras = ['11955810235', '11955810264', '11955810274', '11955810285'];
  for (const u of gradeBExtras) {
    items.push({
      unique: u,
      project: '1195581',
      productType: 'Notebook',
      grade: 'Grade B',
      auditor: 'Dario Gonzales',
      isAudited: true,
      isExcluded: false,
      requiresEvidence: false,
    });
  }

  const onedriveEntries = [];
  for (let i = 1; i <= 91; i++) {
    const u = `1195581${String(i).padStart(4, '0')}`;
    onedriveEntries.push({ name: `${u} photo1.jpg`, uploader: 'Dario Gonzales', isFolder: false });
    if (i <= 4) {
      onedriveEntries.push({ name: `${u} photo2.jpg`, uploader: 'Dario Gonzales', isFolder: false });
    }
  }
  for (const u of gradeBExtras) {
    onedriveEntries.push({ name: `${u} extra.jpg`, uploader: 'Luis Angel Espinoza Quispe', isFolder: false });
  }

  const rec = Core.reconcileEvidence(items, onedriveEntries, { projectId: '1195581' });
  assert.equal(rec.summary.totalRequired, 168);
  assert.equal(rec.summary.coveredCount, 91);
  assert.equal(rec.summary.missingCount, 77);
  assert.equal(rec.summary.totalOneDriveUniques, 95);
  assert.equal(rec.summary.extraUniqueCount, 4);
  assert.equal(rec.summary.multiFileUniqueCount, 4);
  assert.deepEqual(rec.summary.extraByCategory, [{ label: 'Grade B', count: 4 }]);
  assert.deepEqual(
    rec.extraInOneDrive.map((e) => e.unique),
    ['11955810235', '11955810264', '11955810274', '11955810285']
  );
});

test('lookupAuditorTeamsUser y buildTeamsChatDeepLink generan enlaces oficiales de Teams y protegen listas largas (55+)', () => {
  const dir = { ...Core.DEFAULT_TEAMS_DIRECTORY };
  assert.equal(Core.isValidTeamsUser('dariog@sa.epctech.com'), true);
  assert.equal(Core.isValidTeamsUser('no-es-correo'), false);
  assert.equal(Core.lookupAuditorTeamsUser('Dario Gonzales', dir), 'dariog@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Darío Gonzáles', dir), 'dariog@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Luis Angel Espinoza Quispe', dir), 'luisqu@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Josselyn Raquel Gutierrez Hurtado', dir), 'josselyngh@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Andreu Jesus Zapata Oscco', dir), 'andreuz@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Cesar Rojas Castro', dir), 'cesarrc@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Daniel Cardenas Lopez', dir), 'danielcar@sa.epctech.com');
  assert.equal(Core.lookupAuditorTeamsUser('Daniel Perez Gomez', dir), '', 'No debe confundir a otro Daniel distinto');
  assert.equal(Core.lookupAuditorTeamsUser('Rodrigo Baca Monge', dir), '');

  // Mensaje corto: sin recorte
  const shortLink = Core.buildTeamsChatDeepLink(
    'dariog@sa.epctech.com',
    'Hola Dario, faltan 2 fotos:\n- 11955810001 (Grade C)\n- 11955810002 (Grade D)'
  );
  assert.ok(shortLink);
  assert.ok(shortLink.url.startsWith('https://teams.microsoft.com/l/chat/0/0?users=dariog%40sa.epctech.com&message='));
  assert.equal(shortLink.truncated, false);

  // Caso real Dario (55 Uniques): con modo compacto entran los 55 COMPLETOS sin recortar nada (< 2,048 chars)
  const missing55 = Array.from({ length: 55 }, (_, i) => ({
    unique: `1195581${String(i + 1).padStart(4, '0')}`,
    grade: i < 54 ? 'Grade C' : 'Grade D',
    model: 'LATITUDE 3420',
    auditor: 'Dario Gonzales',
  }));
  const rec55 = { projectId: '1195581', missing: missing55 };
  const full55 = Core.buildTeamsAlertMessage(rec55, 'Dario Gonzales');
  const compact55 = Core.buildTeamsAlertMessage(rec55, 'Dario Gonzales', { compact: true });
  const link55 = Core.buildTeamsChatDeepLink('dariog@sa.epctech.com', full55, { compactMessage: compact55 });
  assert.ok(link55);
  assert.equal(link55.compacted, true);
  assert.equal(link55.truncated, false, 'Los 55 Uniques deben caber completos sin recorte');
  assert.ok(link55.url.length < 2048, `URL debe cumplir INTERNET_MAX_URL_LENGTH (<2048), fue ${link55.url.length}`);
  assert.ok(link55.sentMessage.includes('11955810055'), 'Debe incluir hasta el último Unique (#55)');

  // Caso extremo (150 Uniques): recorta por línea completa manteniéndose bajo 2,048 chars
  const missing150 = Array.from({ length: 150 }, (_, i) => ({
    unique: `1195581${String(i + 1).padStart(4, '0')}`,
    grade: 'Grade C',
    model: 'LATITUDE 3420',
    auditor: 'Dario Gonzales',
  }));
  const rec150 = { projectId: '1195581', missing: missing150 };
  const full150 = Core.buildTeamsAlertMessage(rec150, 'Dario Gonzales');
  const compact150 = Core.buildTeamsAlertMessage(rec150, 'Dario Gonzales', { compact: true });
  const link150 = Core.buildTeamsChatDeepLink('dariog@sa.epctech.com', full150, { compactMessage: compact150 });
  assert.ok(link150);
  assert.equal(link150.truncated, true);
  assert.equal(link150.fullMessage, full150);
  assert.ok(link150.url.length < 2048, `URL debe mantenerse segura (<2048 chars), fue ${link150.url.length}`);
  assert.ok(link150.sentMessage.includes('Ctrl+V'));

  // Correo inválido devuelve null
  assert.equal(Core.buildTeamsChatDeepLink('invalido', 'Hola'), null);
});
