// Controlador del tablero Aut Super (dashboard.html).
// 100% local: lee el Excel de iinvision, construye la tabla dinámica (con copia PNG para correo),
// coordina el escaneo en OneDrive sin descargas y presenta las alertas Grado C/D por responsable.
(() => {
  'use strict';

  const Xlsx = window.AutSuperXlsx;
  const Core = window.AutSuperCore;

  const STORAGE_BASE_URL = 'autSuperBaseUrl';
  const PENDING_KEY = 'autSuperPendingScan';
  const SCANS_KEY = 'autSuperScans';
  const LAST_SCAN_KEY = 'autSuperLastScan';

  const state = {
    baseUrl: Core.DEFAULT_ONEDRIVE_BASE_URL,
    fileName: '',
    sheetName: '',
    dataset: null,
    selectedProductTypes: null, // null = (Todas)
    showAuditorsInPivot: false,
    scan: null, // { projectId, folderState, scannedAt, items, source }
    reconciliation: null,
    statusFilter: 'all', // all | missing | other_uploader | ok | Grade C | Grade D
    auditorFilter: '',
    searchText: '',
  };

  const $ = (id) => document.getElementById(id);

  const el = {
    projectBadge: $('projectBadge'),
    langBadge: $('langBadge'),
    heroSubtitle: $('heroSubtitle'),
    btnToggleConfig: $('btnToggleConfig'),
    btnReset: $('btnReset'),
    configPanel: $('configPanel'),
    btnCloseConfig: $('btnCloseConfig'),
    inputBaseUrl: $('inputBaseUrl'),
    btnSaveConfig: $('btnSaveConfig'),
    btnRestoreConfig: $('btnRestoreConfig'),

    stepImport: $('stepImport'),
    btnPickExcel: $('btnPickExcel'),
    dropZone: $('dropZone'),
    fileExcel: $('fileExcel'),
    importSummary: $('importSummary'),
    importError: $('importError'),

    stepPivot: $('stepPivot'),
    btnToggleAuditors: $('btnToggleAuditors'),
    btnCopyPivotImg: $('btnCopyPivotImg'),
    btnDownloadPivotImg: $('btnDownloadPivotImg'),
    btnCopyPivotText: $('btnCopyPivotText'),
    pivotTypeChips: $('pivotTypeChips'),
    pivotCopyFeedback: $('pivotCopyFeedback'),
    pivotTableContainer: $('pivotTableContainer'),

    stepOneDrive: $('stepOneDrive'),
    btnVerifyOneDrive: $('btnVerifyOneDrive'),
    btnPickLocalFolder: $('btnPickLocalFolder'),
    fileLocalFolder: $('fileLocalFolder'),
    targetFolderLabel: $('targetFolderLabel'),
    linkOpenOneDrive: $('linkOpenOneDrive'),
    scanStatusPill: $('scanStatusPill'),
    oneDriveNotice: $('oneDriveNotice'),

    stepResults: $('stepResults'),
    btnCopyTeamsAll: $('btnCopyTeamsAll'),
    btnExportCsv: $('btnExportCsv'),
    kpiGrid: $('kpiGrid'),
    auditorCards: $('auditorCards'),
    statusFilterChips: $('statusFilterChips'),
    selectAuditorFilter: $('selectAuditorFilter'),
    inputSearch: $('inputSearch'),
    detailTableBody: $('detailTableBody'),
    extraPanels: $('extraPanels'),
    toastGlobal: $('toastGlobal'),
  };

  let toastTimer = null;
  function showToast(msg) {
    el.toastGlobal.textContent = msg;
    el.toastGlobal.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.toastGlobal.hidden = true;
    }, 3200);
  }

  function escapeHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function formatTime(ts) {
    if (!ts) return '';
    try {
      return new Date(ts).toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
    } catch (_) {
      return '';
    }
  }

  async function storageGet(keys) {
    if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local) {
      return chrome.storage.local.get(keys);
    }
    return {};
  }

  async function storageSet(obj) {
    if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local) {
      return chrome.storage.local.set(obj);
    }
  }

  // ---------- Importación de Excel (.xlsx / .csv) ----------
  async function handleExcelFile(file) {
    if (!file) return;
    el.importError.hidden = true;
    try {
      const lower = (file.name || '').toLowerCase();
      let rows;
      let sheetName = 'CSV';
      if (lower.endsWith('.xlsx')) {
        const buf = await file.arrayBuffer();
        const parsed = await Xlsx.parseXlsx(buf);
        rows = parsed.rows;
        sheetName = parsed.sheetName;
      } else {
        const text = await file.text();
        rows = Xlsx.parseDelimitedText(text);
      }

      const dataset = Core.normalizeIinvisionRows(rows);
      if (!dataset.items.length) {
        throw new Error('No se encontraron equipos con código Unique válido en el archivo.');
      }

      state.fileName = file.name;
      state.sheetName = sheetName;
      state.dataset = dataset;
      state.selectedProductTypes = null;
      state.statusFilter = 'all';
      state.auditorFilter = '';
      state.searchText = '';
      state.scan = null;
      state.reconciliation = null;

      // Comprobar si ya existe un escaneo reciente guardado en OneDrive para este proyecto
      const saved = await storageGet([SCANS_KEY]);
      const scans = (saved && saved[SCANS_KEY]) || {};
      if (dataset.primaryProject && scans[dataset.primaryProject]) {
        state.scan = { ...scans[dataset.primaryProject], source: 'onedrive' };
      }

      renderAll();
      showToast(`Excel cargado: Proyecto ${dataset.primaryProject || '—'} (${dataset.items.length} equipos)`);
    } catch (err) {
      el.importError.textContent = `No se pudo leer el archivo: ${err && err.message ? err.message : err}`;
      el.importError.hidden = false;
    }
  }

  // ---------- Render: encabezado e importación ----------
  function renderHeaderAndImport() {
    if (!state.dataset) {
      el.projectBadge.hidden = true;
      el.langBadge.hidden = true;
      el.btnReset.hidden = true;
      el.heroSubtitle.textContent =
        'Verificador de cierre de proyectos · Tabla dinámica para correo y evidencias Grado C/D en OneDrive';
      el.importSummary.hidden = true;
      el.stepImport.dataset.state = 'active';
      el.stepPivot.hidden = true;
      el.stepOneDrive.hidden = true;
      el.stepResults.hidden = true;
      return;
    }

    const ds = state.dataset;
    const reqCount = ds.items.filter((i) => i.requiresEvidence).length;
    const cCount = ds.items.filter((i) => i.requiresEvidence && i.grade === 'Grade C').length;
    const dCount = ds.items.filter((i) => i.requiresEvidence && i.grade === 'Grade D').length;
    const unaudited = ds.items.filter((i) => !i.isAudited).length;

    el.projectBadge.textContent = `Proyecto ${ds.primaryProject || 'Sin N°'}`;
    el.projectBadge.hidden = false;
    el.langBadge.textContent = ds.language === 'es' ? 'Excel ES' : 'Excel EN';
    el.langBadge.hidden = false;
    el.btnReset.hidden = false;
    el.heroSubtitle.textContent = [ds.client, ds.locationName].filter(Boolean).join(' · ') || state.fileName;

    el.stepImport.dataset.state = 'done';
    el.importSummary.hidden = false;
    el.importSummary.innerHTML =
      `<span class="meta-chip">Archivo: <strong>${escapeHtml(state.fileName)}</strong> (${escapeHtml(state.sheetName)})</span>` +
      `<span class="meta-chip">Equipos totales: <strong>${ds.items.length}</strong></span>` +
      `<span class="meta-chip">Requieren foto/video (C+D): <strong>${reqCount}</strong> (C: ${cCount} · D: ${dCount})</span>` +
      (unaudited > 0
        ? `<span class="meta-chip meta-chip-warn">Sin auditar en Excel: <strong>${unaudited}</strong></span>`
        : '');

    el.stepPivot.hidden = false;
    el.stepOneDrive.hidden = false;
  }

  // ---------- Render: Tabla dinámica (Paso 2) ----------
  function getCurrentPivot() {
    if (!state.dataset) return null;
    return Core.buildPivotTable(state.dataset.items, {
      productTypes: state.selectedProductTypes,
    });
  }

  function renderPivot() {
    const pivot = getCurrentPivot();
    if (!pivot) return;

    el.stepPivot.dataset.state = 'done';
    el.btnToggleAuditors.textContent = state.showAuditorsInPivot ? 'Vista compacta (correo)' : 'Expandir auditores';

    // Chips de filtro por Tipo de producto
    const isAll = !state.selectedProductTypes || state.selectedProductTypes.length === 0;
    const chipsHtml = [
      `<button type="button" class="chip ${isAll ? 'active' : ''}" data-pt="__ALL__">(Todas) · ${state.dataset.items.length}</button>`,
      ...pivot.productTypes.map((pt) => {
        const active = !isAll && state.selectedProductTypes.includes(pt.name);
        return `<button type="button" class="chip ${active ? 'active' : ''}" data-pt="${escapeHtml(pt.name)}">${escapeHtml(pt.name)} · ${pt.count}</button>`;
      }),
    ].join('');
    el.pivotTypeChips.innerHTML = chipsHtml;

    el.pivotTypeChips.querySelectorAll('button[data-pt]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const pt = btn.getAttribute('data-pt');
        if (pt === '__ALL__') {
          state.selectedProductTypes = null;
        } else {
          const cur = new Set(state.selectedProductTypes || []);
          if (cur.has(pt)) cur.delete(pt);
          else cur.add(pt);
          state.selectedProductTypes = cur.size > 0 && cur.size < pivot.productTypes.length ? [...cur] : null;
        }
        renderPivot();
      });
    });

    // Render tabla estilo Excel (fiel a image_2.png)
    const rowsHtml = [];
    for (const proj of pivot.projects) {
      rowsHtml.push(
        `<tr class="row-project"><td>${escapeHtml(proj.project)}</td><td class="num">${proj.total}</td></tr>`
      );
      for (const gr of proj.grades) {
        rowsHtml.push(
          `<tr class="row-grade"><td>${escapeHtml(gr.grade)}</td><td class="num">${gr.total}</td></tr>`
        );
        if (state.showAuditorsInPivot) {
          for (const aud of gr.auditors) {
            rowsHtml.push(
              `<tr class="row-auditor"><td>${escapeHtml(aud.auditor)}</td><td class="num">${aud.total}</td></tr>`
            );
          }
        }
      }
    }

    el.pivotTableContainer.innerHTML =
      `<table class="excel-pivot">` +
      `<thead><tr><th>Etiquetas de fila</th><th class="num">Cuenta de Único</th></tr></thead>` +
      `<tbody>${rowsHtml.join('')}</tbody>` +
      `<tfoot><tr class="row-total"><td>Total general</td><td class="num">${pivot.grandTotal}</td></tr></tfoot>` +
      `</table>`;
  }

  /**
   * Genera un PNG nítido (2x HiDPI) con el estilo exacto de la tabla dinámica de Excel (image_2.png)
   * listo para pegar en el correo electrónico.
   * @returns {Promise<Blob>}
   */
  function renderPivotToPngBlob() {
    const pivot = getCurrentPivot();
    if (!pivot) return Promise.reject(new Error('Sin datos de tabla dinámica.'));

    const lines = [];
    lines.push({ kind: 'header', left: 'Etiquetas de fila', right: 'Cuenta de Único' });
    for (const proj of pivot.projects) {
      lines.push({ kind: 'project', left: proj.project, right: String(proj.total) });
      for (const gr of proj.grades) {
        lines.push({ kind: 'grade', left: gr.grade, right: String(gr.total) });
        if (state.showAuditorsInPivot) {
          for (const aud of gr.auditors) {
            lines.push({ kind: 'auditor', left: aud.auditor, right: String(aud.total) });
          }
        }
      }
    }
    lines.push({ kind: 'total', left: 'Total general', right: String(pivot.grandTotal) });

    const scale = 2;
    const padX = 12;
    const rowH = 28;
    const headerH = 32;
    const width = state.showAuditorsInPivot ? 420 : 350;
    const height = headerH + (lines.length - 1) * rowH + 4;

    const canvas = document.createElement('canvas');
    canvas.width = width * scale;
    canvas.height = height * scale;
    const ctx = canvas.getContext('2d');
    ctx.scale(scale, scale);

    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);

    let y = 0;
    for (const row of lines) {
      const h = row.kind === 'header' ? headerH : rowH;
      if (row.kind === 'header') {
        ctx.fillStyle = '#4472C4';
        ctx.fillRect(0, y, width, h);
        ctx.fillStyle = '#FFFFFF';
        ctx.font = 'bold 14px Calibri, "Segoe UI", Arial, sans-serif';
      } else if (row.kind === 'project') {
        ctx.fillStyle = '#D9E1F2';
        ctx.fillRect(0, y, width, h);
        ctx.strokeStyle = '#8EA9DB';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(0, y + 0.5);
        ctx.lineTo(width, y + 0.5);
        ctx.stroke();
        ctx.fillStyle = '#000000';
        ctx.font = 'bold 14px Calibri, "Segoe UI", Arial, sans-serif';
      } else if (row.kind === 'total') {
        ctx.fillStyle = '#F2F5FA';
        ctx.fillRect(0, y, width, h);
        ctx.strokeStyle = '#4472C4';
        ctx.lineWidth = 1.5;
        ctx.beginPath();
        ctx.moveTo(0, y + 0.75);
        ctx.lineTo(width, y + 0.75);
        ctx.moveTo(0, y + h - 0.75);
        ctx.lineTo(width, y + h - 0.75);
        ctx.stroke();
        ctx.fillStyle = '#000000';
        ctx.font = 'bold 14px Calibri, "Segoe UI", Arial, sans-serif';
      } else if (row.kind === 'auditor') {
        ctx.fillStyle = '#334155';
        ctx.font = '13px Calibri, "Segoe UI", Arial, sans-serif';
      } else {
        ctx.fillStyle = '#000000';
        ctx.font = '14px Calibri, "Segoe UI", Arial, sans-serif';
      }

      const leftX =
        row.kind === 'grade' ? padX + 18 :
        row.kind === 'auditor' ? padX + 34 :
        padX;

      ctx.textBaseline = 'middle';
      ctx.textAlign = 'left';
      ctx.fillText(row.left, leftX, y + h / 2);

      ctx.textAlign = 'right';
      ctx.fillText(row.right, width - padX, y + h / 2);

      y += h;
    }

    return new Promise((resolve, reject) => {
      canvas.toBlob((blob) => {
        if (blob) resolve(blob);
        else reject(new Error('No se pudo renderizar la imagen PNG.'));
      }, 'image/png');
    });
  }

  function buildPivotTsv() {
    const pivot = getCurrentPivot();
    if (!pivot) return '';
    const lines = ['Etiquetas de fila\tCuenta de Único'];
    for (const proj of pivot.projects) {
      lines.push(`${proj.project}\t${proj.total}`);
      for (const gr of proj.grades) {
        lines.push(`  ${gr.grade}\t${gr.total}`);
        if (state.showAuditorsInPivot) {
          for (const aud of gr.auditors) {
            lines.push(`    ${aud.auditor}\t${aud.total}`);
          }
        }
      }
    }
    lines.push(`Total general\t${pivot.grandTotal}`);
    return lines.join('\n');
  }

  // ---------- Render: OneDrive (Paso 3) ----------
  function renderOneDriveSection() {
    if (!state.dataset) return;
    const proj = state.dataset.primaryProject;
    const folderUrl = Core.buildProjectFolderUrl(state.baseUrl, proj);
    el.targetFolderLabel.textContent = `FOTOS DE AUDITORIA / ${proj || '—'}`;
    el.linkOpenOneDrive.href = folderUrl;

    if (!state.scan) {
      el.stepOneDrive.dataset.state = 'active';
      el.scanStatusPill.className = 'status-pill status-idle';
      el.scanStatusPill.textContent = 'Pendiente de escanear';
      el.oneDriveNotice.hidden = true;
      return;
    }

    const s = state.scan;
    const count = (s.items || []).length;
    const when = formatTime(s.scannedAt);
    const origin = s.source === 'local' ? 'Carpeta local' : 'OneDrive';

    if (s.folderState === 'not_found') {
      el.stepOneDrive.dataset.state = 'alert';
      el.scanStatusPill.className = 'status-pill status-warn';
      el.scanStatusPill.textContent = `Carpeta ${proj} no encontrada (${when})`;
      el.oneDriveNotice.className = 'banner banner-err';
      el.oneDriveNotice.textContent =
        `No se encontró la carpeta "${proj}" dentro de FOTOS DE AUDITORIA. Verifica si algún auditor aún no la creó o la nombró distinto.`;
      el.oneDriveNotice.hidden = false;
    } else if (s.folderState === 'empty' || count === 0) {
      el.stepOneDrive.dataset.state = 'alert';
      el.scanStatusPill.className = 'status-pill status-warn';
      el.scanStatusPill.textContent = `Carpeta vacía · 0 archivos (${when})`;
      el.oneDriveNotice.className = 'banner banner-warn';
      el.oneDriveNotice.textContent =
        `La carpeta "${proj}" existe pero no tiene archivos cargados todavía.`;
      el.oneDriveNotice.hidden = false;
    } else {
      el.stepOneDrive.dataset.state = 'done';
      el.scanStatusPill.className = 'status-pill status-ok';
      el.scanStatusPill.textContent = `${origin} leído · ${count} elementos (${when})`;
      el.oneDriveNotice.hidden = true;
    }
  }

  // ---------- Render: Resultados y alertas (Paso 4) ----------
  function renderResults() {
    if (!state.dataset || !state.scan) {
      el.stepResults.hidden = true;
      return;
    }

    const rec = Core.reconcileEvidence(state.dataset.items, state.scan.items || [], {
      projectId: state.dataset.primaryProject,
    });
    state.reconciliation = rec;
    el.stepResults.hidden = false;

    const sum = rec.summary;
    el.stepResults.dataset.state = sum.missingCount > 0 ? 'alert' : 'done';

    // 1) KPIs
    el.kpiGrid.innerHTML =
      `<div class="kpi-card">` +
        `<div class="kpi-label">Requeridos Grado C / D</div>` +
        `<div class="kpi-value">${sum.totalRequired}</div>` +
        `<div class="kpi-sub">Grade C: ${sum.gradeCCount} · Grade D: ${sum.gradeDCount}</div>` +
      `</div>` +
      `<div class="kpi-card kpi-ok">` +
        `<div class="kpi-label">Cubiertos en OneDrive</div>` +
        `<div class="kpi-value">${sum.coveredCount}</div>` +
        `<div class="kpi-sub">${sum.completionPct}% completo (${sum.totalOneDriveFiles} archivos)</div>` +
      `</div>` +
      `<div class="kpi-card ${sum.missingCount > 0 ? 'kpi-danger' : 'kpi-ok'}">` +
        `<div class="kpi-label">${sum.missingCount > 0 ? 'Faltan subir (ALERTA)' : 'Faltantes'}</div>` +
        `<div class="kpi-value">${sum.missingCount}</div>` +
        `<div class="kpi-sub">${sum.missingCount > 0 ? 'Requiere aviso al auditor' : 'Proyecto al 100%'}</div>` +
      `</div>` +
      `<div class="kpi-card ${sum.otherUploaderCount > 0 ? 'kpi-amber' : ''}">` +
        `<div class="kpi-label">Subido por otro usuario</div>` +
        `<div class="kpi-value">${sum.otherUploaderCount}</div>` +
        `<div class="kpi-sub">Aviso informativo (equipo cubierto)</div>` +
      `</div>` +
      `<div class="kpi-card">` +
        `<div class="kpi-label">Extras en OneDrive</div>` +
        `<div class="kpi-value">${sum.extraUniqueCount + sum.unnamedFileCount}</div>` +
        `<div class="kpi-sub">No C/D: ${sum.extraUniqueCount} · Sin Unique: ${sum.unnamedFileCount}</div>` +
      `</div>`;

    // 2) Tarjetas por Auditor
    if (!rec.byAuditor.length) {
      el.auditorCards.innerHTML = '<p class="muted">Este proyecto no tiene equipos auditados Grado C o D.</p>';
    } else {
      el.auditorCards.innerHTML = rec.byAuditor
        .map((a) => {
          const miss = a.missing > 0;
          return (
            `<div class="auditor-card ${miss ? 'has-missing' : ''}">` +
              `<div class="auditor-top">` +
                `<span class="auditor-name" data-filter-aud="${escapeHtml(a.auditor)}" title="Filtrar tabla por este auditor">${escapeHtml(a.auditor)}</span>` +
                `<span class="auditor-pct ${miss ? 'pct-miss' : 'pct-ok'}">${a.covered}/${a.totalRequired} (${a.completionPct}%)</span>` +
              `</div>` +
              `<div class="progress-track"><div class="progress-fill ${miss ? 'has-missing' : ''}" style="width:${a.completionPct}%"></div></div>` +
              `<div class="auditor-stats">` +
                `<span>OK: <strong>${a.ok}</strong></span>` +
                (a.otherUploader > 0 ? `<span>Otro usuario: <strong>${a.otherUploader}</strong></span>` : '') +
                `<span>Faltan: <strong style="color:${miss ? '#DC2626' : '#047857'}">${a.missing}</strong></span>` +
              `</div>` +
              `<div class="auditor-actions">` +
                `<button type="button" class="btn btn-sm" data-filter-aud="${escapeHtml(a.auditor)}">Ver equipos</button>` +
                (miss
                  ? `<button type="button" class="btn btn-sm btn-warn" data-teams-aud="${escapeHtml(a.auditor)}">Copiar alerta Teams</button>`
                  : '') +
              `</div>` +
            `</div>`
          );
        })
        .join('');

      el.auditorCards.querySelectorAll('[data-filter-aud]').forEach((node) => {
        node.addEventListener('click', () => {
          const aud = node.getAttribute('data-filter-aud');
          state.auditorFilter = state.auditorFilter === aud ? '' : aud;
          el.selectAuditorFilter.value = state.auditorFilter;
          renderDetailTable();
        });
      });

      el.auditorCards.querySelectorAll('[data-teams-aud]').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const aud = btn.getAttribute('data-teams-aud');
          const msg = Core.buildTeamsAlertMessage(rec, aud);
          await copyText(msg, `Alerta de ${aud} copiada para Teams`);
        });
      });
    }

    // 3) Selector de auditor
    const prevAud = state.auditorFilter;
    el.selectAuditorFilter.innerHTML =
      '<option value="">Todos los auditores</option>' +
      rec.byAuditor
        .map((a) => `<option value="${escapeHtml(a.auditor)}">${escapeHtml(a.auditor)} (${a.missing} falt.)</option>`)
        .join('');
    el.selectAuditorFilter.value = prevAud;

    // 4) Chips de filtro de estado
    const filters = [
      { id: 'all', label: `Todos (${sum.totalRequired})`, cls: '' },
      { id: 'missing', label: `Faltantes (${sum.missingCount})`, cls: 'chip-danger' },
      { id: 'other_uploader', label: `Otro usuario (${sum.otherUploaderCount})`, cls: 'chip-amber' },
      { id: 'ok', label: `OK (${sum.okCount})`, cls: 'chip-ok' },
      { id: 'Grade C', label: `Grade C (${sum.gradeCCount})`, cls: '' },
      { id: 'Grade D', label: `Grade D (${sum.gradeDCount})`, cls: '' },
    ];
    el.statusFilterChips.innerHTML = filters
      .map(
        (f) =>
          `<button type="button" class="chip ${f.cls} ${state.statusFilter === f.id ? 'active' : ''}" data-sf="${f.id}">${f.label}</button>`
      )
      .join('');

    el.statusFilterChips.querySelectorAll('button[data-sf]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.statusFilter = btn.getAttribute('data-sf');
        renderResults();
      });
    });

    renderDetailTable();
    renderExtraPanels(rec);
  }

  function renderDetailTable() {
    const rec = state.reconciliation;
    if (!rec) return;
    const q = Core.normalizeText(state.searchText);

    const filtered = rec.rows.filter((r) => {
      if (state.statusFilter === 'missing' && r.checkStatus !== 'missing') return false;
      if (state.statusFilter === 'other_uploader' && r.checkStatus !== 'other_uploader') return false;
      if (state.statusFilter === 'ok' && r.checkStatus !== 'ok') return false;
      if (state.statusFilter === 'Grade C' && r.grade !== 'Grade C') return false;
      if (state.statusFilter === 'Grade D' && r.grade !== 'Grade D') return false;
      if (state.auditorFilter && (r.auditor || '(Sin auditor)') !== state.auditorFilter) return false;
      if (q) {
        const hay = Core.normalizeText(
          [r.unique, r.model, r.serial, r.auditor, r.damages, ...r.uploaders, ...r.files.map((f) => f.name)].join(' ')
        );
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    if (!filtered.length) {
      el.detailTableBody.innerHTML =
        '<tr><td colspan="7" style="text-align:center;color:#51607F;padding:20px;">No hay equipos que coincidan con los filtros actuales.</td></tr>';
      return;
    }

    el.detailTableBody.innerHTML = filtered
      .map((r) => {
        const trClass = r.checkStatus === 'missing' ? 'tr-missing' : r.checkStatus === 'other_uploader' ? 'tr-other' : '';
        const pill =
          r.checkStatus === 'missing'
            ? '<span class="pill-state pill-missing">FALTA EVIDENCIA</span>'
            : r.checkStatus === 'other_uploader'
              ? '<span class="pill-state pill-other">OK · OTRO USUARIO</span>'
              : '<span class="pill-state pill-ok">OK</span>';

        const gradeCls = r.grade === 'Grade D' ? 'grade-d' : 'grade-c';

        let evHtml = '<span class="uploader-miss">Sin archivos en OneDrive</span>';
        if (r.fileCount > 0) {
          const parts = [];
          if (r.photoCount > 0) parts.push(`${r.photoCount} ${r.photoCount === 1 ? 'foto' : 'fotos'}`);
          if (r.videoCount > 0) parts.push(`${r.videoCount} ${r.videoCount === 1 ? 'video' : 'videos'}`);
          if (r.otherCount > 0) parts.push(`${r.otherCount} archivo(s)`);
          const summary = parts.join(' · ') || `${r.fileCount} archivo(s)`;
          const fileItems = r.files.map((f) => `<li>${escapeHtml(f.name)}</li>`).join('');
          evHtml =
            `<details class="file-list-details">` +
              `<summary>${escapeHtml(summary)}</summary>` +
              `<ul>${fileItems}</ul>` +
            `</details>`;
        }

        let uploaderHtml;
        if (r.checkStatus === 'missing') {
          uploaderHtml = `<span class="uploader-miss">Debió subir: ${escapeHtml(r.auditor || 'Sin auditor')}</span>`;
        } else if (r.checkStatus === 'other_uploader') {
          uploaderHtml = `<span class="uploader-warn">${escapeHtml(r.uploaders.join(', '))}</span><div class="cell-damages">Auditó: ${escapeHtml(r.auditor)}</div>`;
        } else {
          uploaderHtml = escapeHtml(r.uploaders.join(', ') || '—');
        }

        return (
          `<tr class="${trClass}">` +
            `<td>${pill}</td>` +
            `<td><a class="unique-link" href="${escapeHtml(r.iinvisionUrl)}" target="_blank" rel="noopener noreferrer" title="Abrir ficha en iinvision">${escapeHtml(r.unique)}</a></td>` +
            `<td><span class="grade-tag ${gradeCls}">${escapeHtml(r.grade)}</span></td>` +
            `<td><div class="cell-model">${escapeHtml(r.model || r.productType)}</div>` +
              (r.damages ? `<div class="cell-damages">${escapeHtml(r.damages)}</div>` : '') +
            `</td>` +
            `<td>${escapeHtml(r.auditor || '(Sin auditor)')}</td>` +
            `<td>${evHtml}</td>` +
            `<td>${uploaderHtml}</td>` +
          `</tr>`
        );
      })
      .join('');
  }

  function renderExtraPanels(rec) {
    const blocks = [];

    if (rec.subfolders.length > 0) {
      blocks.push(
        `<details class="extra-box" open>` +
          `<summary>⚠️ Subcarpetas detectadas dentro del proyecto (${rec.subfolders.length})</summary>` +
          `<p class="muted">Revisa si algún auditor colocó fotos dentro de una subcarpeta en lugar de la raíz del proyecto:</p>` +
          `<ul>${rec.subfolders.map((f) => `<li><strong>${escapeHtml(f.name)}</strong>${f.uploader ? ` — ${escapeHtml(f.uploader)}` : ''}</li>`).join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.extraInOneDrive.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Archivos en OneDrive que no corresponden a Grado C/D (${rec.extraInOneDrive.length} uniques)</summary>` +
          `<ul>${rec.extraInOneDrive
            .map(
              (e) =>
                `<li><strong>${escapeHtml(e.unique)}</strong> (${e.fileCount} arch.) — ${escapeHtml(e.reason)}` +
                (e.uploaders.length ? ` · Subió: ${escapeHtml(e.uploaders.join(', '))}` : '') +
                `</li>`
            )
            .join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.unnamedFiles.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Archivos en OneDrive sin código Unique de 11 dígitos (${rec.unnamedFiles.length})</summary>` +
          `<ul>${rec.unnamedFiles
            .map((f) => `<li><strong>${escapeHtml(f.name)}</strong>${f.uploader ? ` — ${escapeHtml(f.uploader)}` : ''}</li>`)
            .join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.unauditedItems.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Equipos sin auditar en el Excel (${rec.unauditedItems.length} — excluidos de exigencia C/D)</summary>` +
          `<ul>${rec.unauditedItems
            .map(
              (it) =>
                `<li><a class="unique-link" href="${escapeHtml(it.iinvisionUrl)}" target="_blank" rel="noopener noreferrer">${escapeHtml(it.unique)}</a> · ${escapeHtml(it.productType)} · Estado: <strong>${escapeHtml(it.status || 'Sin estado')}</strong></li>`
            )
            .join('')}</ul>` +
        `</details>`
      );
    }

    el.extraPanels.innerHTML = blocks.join('');
  }

  function renderAll() {
    renderHeaderAndImport();
    renderPivot();
    renderOneDriveSection();
    renderResults();
  }

  // ---------- Utilidades de copia y descarga ----------
  async function copyText(text, okMsg) {
    try {
      await navigator.clipboard.writeText(text);
      showToast(okMsg || 'Copiado al portapapeles');
    } catch (_) {
      const ta = document.createElement('textarea');
      ta.value = text;
      document.body.append(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
      showToast(okMsg || 'Copiado al portapapeles');
    }
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  // ---------- Eventos de UI ----------
  el.btnToggleConfig.addEventListener('click', () => {
    el.inputBaseUrl.value = state.baseUrl;
    el.configPanel.hidden = !el.configPanel.hidden;
  });
  el.btnCloseConfig.addEventListener('click', () => {
    el.configPanel.hidden = true;
  });
  el.btnSaveConfig.addEventListener('click', async () => {
    const v = (el.inputBaseUrl.value || '').trim();
    if (!v.startsWith('https://')) {
      showToast('Ingresa una URL válida de SharePoint/OneDrive (https://...)');
      return;
    }
    state.baseUrl = v;
    await storageSet({ [STORAGE_BASE_URL]: v });
    el.configPanel.hidden = true;
    renderOneDriveSection();
    showToast('Enlace base de OneDrive guardado');
  });
  el.btnRestoreConfig.addEventListener('click', async () => {
    state.baseUrl = Core.DEFAULT_ONEDRIVE_BASE_URL;
    el.inputBaseUrl.value = state.baseUrl;
    await storageSet({ [STORAGE_BASE_URL]: state.baseUrl });
    renderOneDriveSection();
    showToast('Enlace base EPC restaurado');
  });

  el.btnReset.addEventListener('click', () => {
    state.dataset = null;
    state.scan = null;
    state.reconciliation = null;
    state.fileName = '';
    el.fileExcel.value = '';
    renderAll();
  });

  el.btnPickExcel.addEventListener('click', () => el.fileExcel.click());
  el.dropZone.addEventListener('click', () => el.fileExcel.click());
  el.dropZone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      el.fileExcel.click();
    }
  });
  el.dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    el.dropZone.classList.add('is-dragover');
  });
  el.dropZone.addEventListener('dragleave', () => el.dropZone.classList.remove('is-dragover'));
  el.dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    el.dropZone.classList.remove('is-dragover');
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) handleExcelFile(file);
  });
  el.fileExcel.addEventListener('change', (e) => {
    const file = e.target.files && e.target.files[0];
    if (file) handleExcelFile(file);
    e.target.value = '';
  });

  el.btnToggleAuditors.addEventListener('click', () => {
    state.showAuditorsInPivot = !state.showAuditorsInPivot;
    renderPivot();
  });

  el.btnCopyPivotImg.addEventListener('click', async () => {
    try {
      const blob = await renderPivotToPngBlob();
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
      el.pivotCopyFeedback.textContent = '✓ Imagen de tabla dinámica copiada (pega con Ctrl+V en tu correo)';
      el.pivotCopyFeedback.hidden = false;
      showToast('Imagen lista para pegar en el correo');
    } catch (err) {
      el.pivotCopyFeedback.textContent = 'No se pudo copiar imagen directo; usa "Descargar PNG".';
      el.pivotCopyFeedback.hidden = false;
    }
  });

  el.btnDownloadPivotImg.addEventListener('click', async () => {
    try {
      const blob = await renderPivotToPngBlob();
      const proj = (state.dataset && state.dataset.primaryProject) || 'proyecto';
      downloadBlob(blob, `Tabla_Dinamica_${proj}.png`);
      showToast('Imagen PNG descargada');
    } catch (_) {
      showToast('No se pudo generar el PNG');
    }
  });

  el.btnCopyPivotText.addEventListener('click', () => {
    copyText(buildPivotTsv(), 'Tabla copiada (lista para pegar en Excel o correo)');
  });

  el.btnVerifyOneDrive.addEventListener('click', async () => {
    if (!state.dataset) return;
    const proj = state.dataset.primaryProject;
    const url = Core.buildProjectFolderUrl(state.baseUrl, proj);
    await storageSet({
      [PENDING_KEY]: {
        projectId: proj,
        requestedAt: Date.now(),
      },
    });
    el.scanStatusPill.className = 'status-pill status-wait';
    el.scanStatusPill.textContent = `Esperando lectura de OneDrive (${proj})…`;
    window.open(url, '_blank', 'noopener');
    showToast(`Abriendo carpeta ${proj} en OneDrive para lectura automática…`);
  });

  el.btnPickLocalFolder.addEventListener('click', () => el.fileLocalFolder.click());
  el.fileLocalFolder.addEventListener('change', (e) => {
    const files = [...(e.target.files || [])];
    e.target.value = '';
    if (!files.length) return;
    state.scan = {
      projectId: (state.dataset && state.dataset.primaryProject) || '',
      folderState: 'ok',
      scannedAt: Date.now(),
      source: 'local',
      items: files.map((f) => ({
        rowId: f.webkitRelativePath || f.name,
        name: f.name,
        uploader: '',
        isFolder: false,
      })),
    };
    renderOneDriveSection();
    renderResults();
    showToast(`${files.length} archivos leídos desde carpeta local (sin subir nada)`);
  });

  el.selectAuditorFilter.addEventListener('change', () => {
    state.auditorFilter = el.selectAuditorFilter.value;
    renderDetailTable();
  });

  el.inputSearch.addEventListener('input', () => {
    state.searchText = el.inputSearch.value;
    renderDetailTable();
  });

  el.btnCopyTeamsAll.addEventListener('click', () => {
    if (!state.reconciliation) return;
    copyText(Core.buildTeamsAlertMessage(state.reconciliation), 'Alerta completa copiada para Teams');
  });

  el.btnExportCsv.addEventListener('click', () => {
    if (!state.reconciliation) return;
    const csv = Core.buildReportCsv(state.reconciliation);
    const proj = (state.dataset && state.dataset.primaryProject) || 'proyecto';
    downloadBlob(new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8' }), `Verificacion_CD_${proj}.csv`);
    showToast('Reporte CSV exportado');
  });

  // ---------- Escucha en vivo de escaneos enviados desde OneDrive ----------
  if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.onChanged) {
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area !== 'local') return;
      if (changes[LAST_SCAN_KEY] && changes[LAST_SCAN_KEY].newValue) {
        const incoming = changes[LAST_SCAN_KEY].newValue;
        if (!state.dataset) return;
        const proj = state.dataset.primaryProject;
        if (!proj || incoming.projectId === proj || incoming.projectId === 'CARPETA') {
          state.scan = { ...incoming, source: 'onedrive' };
          renderOneDriveSection();
          renderResults();
          showToast(`OneDrive actualizado: ${(incoming.items || []).length} elementos leídos`);
        }
      }
    });
  }

  // ---------- Inicialización ----------
  (async function init() {
    const saved = await storageGet([STORAGE_BASE_URL]);
    if (saved && saved[STORAGE_BASE_URL]) {
      state.baseUrl = saved[STORAGE_BASE_URL];
    }
    el.inputBaseUrl.value = state.baseUrl;
    renderAll();
  })();
})();
