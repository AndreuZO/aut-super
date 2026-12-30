// Controlador del tablero Aut Super (dashboard.html) v0.2.0.
// - Importa .xlsx/.csv de iinvision (ES/EN), excluye BOS/accesorios por defecto.
// - Copia la tabla dinámica como HTML nativo de Excel para pegar directo en correo (Outlook/Gmail).
// - Ejecuta la verificación en OneDrive en segundo plano con animación integrada (sin abrir ventanas encima).
(() => {
  'use strict';

  const Xlsx = window.AutSuperXlsx;
  const XlsxWriter = window.AutSuperXlsxWriter;
  const Core = window.AutSuperCore;

  const STORAGE_BASE_URL = 'autSuperBaseUrl';
  const PROGRESS_KEY = 'autSuperScanProgress';
  const SCANS_KEY = 'autSuperScans';
  const LAST_SCAN_KEY = 'autSuperLastScan';

  const state = {
    baseUrl: Core.DEFAULT_ONEDRIVE_BASE_URL,
    fileName: '',
    sheetName: '',
    rawRows: null,
    dataset: null,
    selectedProductTypes: null, // null = todos los relevantes (excluye BOS y accesorios)
    showAuditorsInPivot: false,
    scanning: false,
    scan: null,
    reconciliation: null,
    statusFilter: 'all',
    auditorFilter: '',
    searchText: '',
  };

  let toastTimer = null;
  let slowScanTimer = null;

  const $ = (id) => document.getElementById(id);

  const el = {
    projectBadge: $('projectBadge'),
    langBadge: $('langBadge'),
    heroSubtitle: $('heroSubtitle'),
    btnPickExcelTop: $('btnPickExcelTop'),
    btnClearData: $('btnClearData'),
    btnToggleConfig: $('btnToggleConfig'),
    configPanel: $('configPanel'),
    btnCloseConfig: $('btnCloseConfig'),
    inputBaseUrl: $('inputBaseUrl'),
    btnSaveConfig: $('btnSaveConfig'),
    btnRestoreConfig: $('btnRestoreConfig'),

    fileExcel: $('fileExcel'),
    fileLocalFolder: $('fileLocalFolder'),
    emptyState: $('emptyState'),
    dropZone: $('dropZone'),
    btnPickExcel: $('btnPickExcel'),
    importError: $('importError'),

    workspace: $('workspace'),
    importStrip: $('importStrip'),

    btnToggleAuditors: $('btnToggleAuditors'),
    btnDownloadExcel: $('btnDownloadExcel'),
    btnCopyPivotHtml: $('btnCopyPivotHtml'),
    pivotTypeChips: $('pivotTypeChips'),
    pivotTableContainer: $('pivotTableContainer'),
    pivotCopyFeedback: $('pivotCopyFeedback'),

    targetFolderLabel: $('targetFolderLabel'),
    linkOpenOneDrive: $('linkOpenOneDrive'),
    btnVerifyOneDrive: $('btnVerifyOneDrive'),
    btnPickLocalFolder: $('btnPickLocalFolder'),
    scanAnimBox: $('scanAnimBox'),
    scanAnimTitle: $('scanAnimTitle'),
    scanAnimSub: $('scanAnimSub'),
    scanAnimBar: $('scanAnimBar'),
    btnFocusScanTab: $('btnFocusScanTab'),
    btnCancelScan: $('btnCancelScan'),
    oneDriveNotice: $('oneDriveNotice'),
    kpiGrid: $('kpiGrid'),
    auditorSection: $('auditorSection'),
    scanMetaTime: $('scanMetaTime'),
    auditorCards: $('auditorCards'),
    preScanPrompt: $('preScanPrompt'),
    preScanCount: $('preScanCount'),

    detailSection: $('detailSection'),
    statusFilterChips: $('statusFilterChips'),
    selectAuditorFilter: $('selectAuditorFilter'),
    inputSearch: $('inputSearch'),
    btnCopyTeamsAll: $('btnCopyTeamsAll'),
    btnExportCsv: $('btnExportCsv'),
    detailTableBody: $('detailTableBody'),
    extraPanels: $('extraPanels'),
    toastGlobal: $('toastGlobal'),
  };

  function showToast(msg) {
    el.toastGlobal.textContent = msg;
    el.toastGlobal.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.toastGlobal.hidden = true;
    }, 3000);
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

  function sendBg(msg) {
    return new Promise((resolve) => {
      if (typeof chrome !== 'undefined' && chrome.runtime && chrome.runtime.sendMessage) {
        chrome.runtime.sendMessage(msg, (res) => resolve(res || { ok: false }));
      } else {
        resolve({ ok: false });
      }
    });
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

      stopScanAnimation();
      state.fileName = file.name;
      state.sheetName = sheetName;
      state.rawRows = rows;
      state.dataset = dataset;
      state.selectedProductTypes = null;
      state.statusFilter = 'all';
      state.auditorFilter = '';
      state.searchText = '';
      state.scan = null;
      state.reconciliation = null;

      // Cargar escaneo previo guardado para este proyecto si existiera
      const saved = await storageGet([SCANS_KEY]);
      const scans = (saved && saved[SCANS_KEY]) || {};
      if (dataset.primaryProject && scans[dataset.primaryProject]) {
        state.scan = { ...scans[dataset.primaryProject], source: 'onedrive' };
      }

      renderAll();
      showToast(`Proyecto ${dataset.primaryProject || '—'} cargado`);
    } catch (err) {
      el.importError.textContent = `No se pudo leer el archivo: ${err && err.message ? err.message : err}`;
      el.importError.hidden = false;
    }
  }

  // ---------- Render: Header y Resumen compacto ----------
  function renderHeader() {
    if (!state.dataset) {
      el.projectBadge.hidden = true;
      el.langBadge.hidden = true;
      el.btnPickExcelTop.hidden = true;
      el.btnClearData.hidden = true;
      el.heroSubtitle.textContent = 'Tabla dinámica para correo y comprobación automática Grado C/D en OneDrive';
      el.emptyState.hidden = false;
      el.workspace.hidden = true;
      return;
    }

    const ds = state.dataset;
    const relevantItems = ds.items.filter((i) => !i.isExcluded);
    const excludedItems = ds.items.filter((i) => i.isExcluded);
    const reqItems = ds.items.filter((i) => i.requiresEvidence);
    const unaudited = ds.items.filter((i) => !i.isExcluded && !i.isAudited);

    el.projectBadge.textContent = `Proyecto ${ds.primaryProject || '—'}`;
    el.projectBadge.hidden = false;
    el.langBadge.textContent = ds.language === 'es' ? 'ES' : 'EN';
    el.langBadge.hidden = false;
    el.btnPickExcelTop.hidden = false;
    el.btnClearData.hidden = false;
    el.heroSubtitle.textContent = [ds.client, ds.locationName].filter(Boolean).join(' · ') || state.fileName;

    el.emptyState.hidden = true;
    el.workspace.hidden = false;

    const exSummary = excludedItems.length
      ? [...new Set(excludedItems.map((i) => i.productType))].join(', ')
      : '';

    el.importStrip.innerHTML =
      `<span class="meta-chip">📄 <strong>${escapeHtml(state.fileName)}</strong></span>` +
      `<span class="meta-chip">Equipos válidos: <strong>${relevantItems.length}</strong></span>` +
      `<span class="meta-chip">Requieren evidencia C/D: <strong>${reqItems.length}</strong></span>` +
      (excludedItems.length > 0
        ? `<span class="meta-chip meta-chip-muted">Excluidos automáticamente: <strong>${excludedItems.length}</strong> (${escapeHtml(exSummary)})</span>`
        : '') +
      (unaudited.length > 0
        ? `<span class="meta-chip meta-chip-warn">Sin auditar: <strong>${unaudited.length}</strong></span>`
        : '');
  }

  // ---------- Render: Tabla Dinámica (estilo Excel para correo) ----------
  function getCurrentPivot() {
    if (!state.dataset) return null;
    return Core.buildPivotTable(state.dataset.items, {
      productTypes: state.selectedProductTypes,
      includeExcluded: false,
    });
  }

  function buildPivotTsv(pivot) {
    const lines = ['Etiquetas de fila\tCuenta de Único'];
    for (const proj of pivot.projects) {
      lines.push(`${proj.project}\t${proj.total}`);
      for (const gr of proj.grades) {
        lines.push(`   ${gr.grade}\t${gr.total}`);
        if (state.showAuditorsInPivot) {
          for (const aud of gr.auditors) {
            lines.push(`      ${aud.auditor}\t${aud.total}`);
          }
        }
      }
    }
    lines.push(`Total general\t${pivot.grandTotal}`);
    return lines.join('\n');
  }

  function renderPivot() {
    const pivot = getCurrentPivot();
    if (!pivot) return;

    el.btnToggleAuditors.textContent = state.showAuditorsInPivot ? '− Auditores' : '+ Auditores';

    const defaultTypes = pivot.productTypes.filter((p) => !p.excluded).map((p) => p.name);
    const activeSet = new Set(state.selectedProductTypes || defaultTypes);
    const isDefaultAll = !state.selectedProductTypes;

    const chips = [
      `<button type="button" class="chip ${isDefaultAll ? 'active' : ''}" data-pt="__DEFAULT__">Equipos (${defaultTypes.reduce((acc, n) => acc + ((pivot.productTypes.find((p) => p.name === n) || {}).count || 0), 0)})</button>`,
      ...pivot.productTypes.map((pt) => {
        const active = !isDefaultAll && activeSet.has(pt.name);
        const cls = pt.excluded ? 'chip chip-excluded' : 'chip';
        const suffix = pt.excluded ? ' · excl.' : '';
        return `<button type="button" class="${cls} ${active ? 'active' : ''}" data-pt="${escapeHtml(pt.name)}" title="${pt.excluded ? 'Excluido automáticamente por ser BOS/accesorio (clic para incluir)' : 'Filtrar por tipo de producto'}">${escapeHtml(pt.name)} (${pt.count}${suffix})</button>`;
      }),
    ];
    el.pivotTypeChips.innerHTML = chips.join('');

    el.pivotTypeChips.querySelectorAll('button[data-pt]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const pt = btn.getAttribute('data-pt');
        if (pt === '__DEFAULT__') {
          state.selectedProductTypes = null;
        } else {
          const cur = new Set(state.selectedProductTypes || defaultTypes);
          if (cur.has(pt)) cur.delete(pt);
          else cur.add(pt);
          state.selectedProductTypes = cur.size > 0 ? [...cur] : null;
        }
        el.pivotCopyFeedback.hidden = true;
        renderPivot();
      });
    });

    const rowsHtml = [];
    for (const proj of pivot.projects) {
      rowsHtml.push(`<tr class="row-project"><td>${escapeHtml(proj.project)}</td><td class="num">${proj.total}</td></tr>`);
      for (const gr of proj.grades) {
        rowsHtml.push(`<tr class="row-grade"><td>${escapeHtml(gr.grade)}</td><td class="num">${gr.total}</td></tr>`);
        if (state.showAuditorsInPivot) {
          for (const aud of gr.auditors) {
            rowsHtml.push(`<tr class="row-auditor"><td>${escapeHtml(aud.auditor)}</td><td class="num">${aud.total}</td></tr>`);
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
   * Copia la tabla dinámica como HTML nativo de Excel (+ TSV plano) para pegar con Ctrl+V
   * directamente en Outlook Desktop, Outlook Web o Gmail con el formato exacto de Excel.
   */
  async function copyPivotHtmlForEmail() {
    const pivot = getCurrentPivot();
    if (!pivot) return;
    const html = Core.buildPivotEmailHtml(pivot, { showAuditors: state.showAuditorsInPivot });
    const tsv = buildPivotTsv(pivot);

    try {
      if (navigator.clipboard && typeof ClipboardItem === 'function') {
        await navigator.clipboard.write([
          new ClipboardItem({
            'text/html': new Blob([html], { type: 'text/html' }),
            'text/plain': new Blob([tsv], { type: 'text/plain' }),
          }),
        ]);
      } else {
        throw new Error('fallback');
      }
    } catch (_) {
      // Fallback DOM selection para copiar HTML enriquecido si ClipboardItem no está disponible
      const holder = document.createElement('div');
      holder.contentEditable = 'true';
      holder.style.position = 'fixed';
      holder.style.left = '-9999px';
      holder.style.top = '0';
      holder.innerHTML = html;
      document.body.append(holder);
      const range = document.createRange();
      range.selectNodeContents(holder);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      document.execCommand('copy');
      sel.removeAllRanges();
      holder.remove();
    }

    el.pivotCopyFeedback.textContent = '✓ Tabla copiada en formato Excel (pega con Ctrl+V directo en tu correo)';
    el.pivotCopyFeedback.hidden = false;
    showToast('Tabla lista para pegar en el correo (Ctrl+V)');
  }

  /**
   * Calcula la etiqueta del filtro de Tipo de producto para la fila 1 de TAB 1 (igual que Excel).
   * @param {object} pivot
   * @returns {string}
   */
  function getPivotFilterLabel(pivot) {
    const activeTypes = state.selectedProductTypes
      ? state.selectedProductTypes
      : pivot.productTypes.filter((p) => !p.excluded).map((p) => p.name);
    if (activeTypes.length === 1) return activeTypes[0];
    if (activeTypes.length === pivot.productTypes.length) return '(Todas)';
    return '(Varios elementos)';
  }

  /**
   * Genera y descarga un libro Excel (.xlsx) nombrado con el número de proyecto ("<proyecto>.xlsx")
   * con dos pestañas: "TAB 1" (tabla dinámica) y "TAB2" (contenido completo importado de iinvision).
   */
  async function downloadProjectExcel() {
    if (!state.dataset || !XlsxWriter) return;
    const pivot = getCurrentPivot();
    if (!pivot) return;

    el.btnDownloadExcel.disabled = true;
    try {
      const bytes = await XlsxWriter.createProjectWorkbook({
        pivot,
        rawRows: state.rawRows || [],
        showAuditors: state.showAuditorsInPivot,
        filterLabel: getPivotFilterLabel(pivot),
      });
      const proj = (state.dataset.primaryProject || 'proyecto').replace(/[^\w-]/g, '');
      const filename = `${proj}.xlsx`;
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      downloadBlob(blob, filename);
      showToast(`Excel descargado: ${filename} (TAB 1 + TAB2)`);
    } catch (err) {
      showToast(`No se pudo generar el Excel: ${err && err.message ? err.message : err}`);
    } finally {
      el.btnDownloadExcel.disabled = false;
    }
  }

  /**
   * Limpia por completo los datos mostrados en pantalla y cancela cualquier comprobación en curso.
   */
  async function clearAllData() {
    if (state.scanning) {
      await sendBg({ type: 'CANCEL_ONEDRIVE_SCAN' });
    }
    stopScanAnimation();
    state.fileName = '';
    state.sheetName = '';
    state.rawRows = null;
    state.dataset = null;
    state.selectedProductTypes = null;
    state.showAuditorsInPivot = false;
    state.scan = null;
    state.reconciliation = null;
    state.statusFilter = 'all';
    state.auditorFilter = '';
    state.searchText = '';
    el.fileExcel.value = '';
    el.fileLocalFolder.value = '';
    el.inputSearch.value = '';
    el.importError.hidden = true;
    el.pivotCopyFeedback.hidden = true;
    renderAll();
    showToast('Datos limpiados');
  }

  // ---------- Animación y flujo de verificación silenciosa en OneDrive ----------
  function startScanAnimation(proj) {
    state.scanning = true;
    el.btnVerifyOneDrive.disabled = true;
    el.btnVerifyOneDrive.textContent = 'Comprobando…';
    el.scanAnimBox.hidden = false;
    el.preScanPrompt.hidden = true;
    el.oneDriveNotice.hidden = true;
    el.btnFocusScanTab.hidden = true;
    el.scanAnimTitle.textContent = `Comprobando proyecto ${proj} en OneDrive…`;
    el.scanAnimSub.textContent = 'Conectando en segundo plano sin abrir otra ventana…';
    el.scanAnimBar.style.width = '18%';

    clearTimeout(slowScanTimer);
    slowScanTimer = setTimeout(() => {
      if (!state.scanning) return;
      el.scanAnimSub.textContent = 'Tardando más de lo usual — si OneDrive pidió iniciar sesión, ábrelo aquí:';
      el.btnFocusScanTab.hidden = false;
    }, 16000);
  }

  function updateScanAnimation(prog) {
    if (!state.scanning || !prog) return;
    const pct = Math.max(18, Math.min(96, prog.pct || 25));
    el.scanAnimBar.style.width = `${pct}%`;
    if (prog.count > 0) {
      el.scanAnimSub.textContent = `Leyendo listado virtualizado… ${prog.count} elementos detectados (0 descargas)`;
    } else {
      el.scanAnimSub.textContent = 'Cargando carpeta en segundo plano…';
    }
  }

  function stopScanAnimation() {
    state.scanning = false;
    clearTimeout(slowScanTimer);
    el.btnVerifyOneDrive.disabled = false;
    el.btnVerifyOneDrive.textContent = state.scan ? 'Reverificar' : 'Verificar OneDrive';
    el.scanAnimBox.hidden = true;
    el.btnFocusScanTab.hidden = true;
  }

  // ---------- Render: Panel OneDrive + KPIs + Auditores ----------
  function renderVerificationPanel() {
    if (!state.dataset) return;
    const proj = state.dataset.primaryProject;
    const folderUrl = Core.buildProjectFolderUrl(state.baseUrl, proj);
    el.targetFolderLabel.textContent = `FOTOS DE AUDITORIA / ${proj || '—'}`;
    el.linkOpenOneDrive.href = folderUrl;

    const reqItems = state.dataset.items.filter((i) => i.requiresEvidence);
    const cCount = reqItems.filter((i) => i.grade === 'Grade C').length;
    const dCount = reqItems.filter((i) => i.grade === 'Grade D').length;
    el.preScanCount.textContent = String(reqItems.length);

    if (!state.scan) {
      el.btnVerifyOneDrive.textContent = state.scanning ? 'Comprobando…' : 'Verificar OneDrive';
      el.oneDriveNotice.hidden = true;
      el.auditorSection.hidden = true;
      el.detailSection.hidden = true;
      el.preScanPrompt.hidden = state.scanning;
      el.kpiGrid.innerHTML =
        `<div class="kpi-mini"><div class="kpi-mini-label">Requeridos C/D</div><div class="kpi-mini-val">${reqItems.length}</div><div class="kpi-mini-sub">C: ${cCount} · D: ${dCount}</div></div>` +
        `<div class="kpi-mini"><div class="kpi-mini-label">Cubiertos</div><div class="kpi-mini-val">—</div><div class="kpi-mini-sub">Pendiente</div></div>` +
        `<div class="kpi-mini"><div class="kpi-mini-label">Faltantes</div><div class="kpi-mini-val">—</div><div class="kpi-mini-sub">Sin verificar</div></div>` +
        `<div class="kpi-mini"><div class="kpi-mini-label">Otro usuario</div><div class="kpi-mini-val">—</div><div class="kpi-mini-sub">Avisos</div></div>`;
      return;
    }

    el.preScanPrompt.hidden = true;
    const s = state.scan;
    const count = (s.items || []).length;
    const when = formatTime(s.scannedAt);
    const origin = s.source === 'local' ? 'Local' : 'OneDrive';

    if (s.folderState === 'not_found') {
      el.oneDriveNotice.className = 'banner banner-err';
      el.oneDriveNotice.textContent = `No se encontró la carpeta "${proj}" en FOTOS DE AUDITORIA (${when}).`;
      el.oneDriveNotice.hidden = false;
    } else if (s.folderState === 'empty' || count === 0) {
      el.oneDriveNotice.className = 'banner banner-warn';
      el.oneDriveNotice.textContent = `La carpeta "${proj}" está vacía · 0 archivos (${when}).`;
      el.oneDriveNotice.hidden = false;
    } else {
      el.oneDriveNotice.hidden = true;
    }

    const rec = Core.reconcileEvidence(state.dataset.items, s.items || [], { projectId: proj });
    state.reconciliation = rec;
    const sum = rec.summary;

    el.kpiGrid.innerHTML =
      `<div class="kpi-mini">` +
        `<div class="kpi-mini-label">Requeridos C/D</div>` +
        `<div class="kpi-mini-val">${sum.totalRequired}</div>` +
        `<div class="kpi-mini-sub">C: ${sum.gradeCCount} · D: ${sum.gradeDCount}</div>` +
      `</div>` +
      `<div class="kpi-mini kpi-ok">` +
        `<div class="kpi-mini-label">Cubiertos</div>` +
        `<div class="kpi-mini-val">${sum.coveredCount}</div>` +
        `<div class="kpi-mini-sub">${sum.completionPct}% (${sum.totalOneDriveFiles} arch.)</div>` +
      `</div>` +
      `<div class="kpi-mini ${sum.missingCount > 0 ? 'kpi-danger' : 'kpi-ok'}">` +
        `<div class="kpi-mini-label">${sum.missingCount > 0 ? 'Faltantes' : 'Completo'}</div>` +
        `<div class="kpi-mini-val">${sum.missingCount}</div>` +
        `<div class="kpi-mini-sub">${sum.missingCount > 0 ? 'Emitir alerta' : 'Todo subido'}</div>` +
      `</div>` +
      `<div class="kpi-mini ${sum.otherUploaderCount > 0 ? 'kpi-amber' : ''}">` +
        `<div class="kpi-mini-label">Otro usuario</div>` +
        `<div class="kpi-mini-val">${sum.otherUploaderCount}</div>` +
        `<div class="kpi-mini-sub">Aviso informativo</div>` +
      `</div>`;

    el.auditorSection.hidden = false;
    el.scanMetaTime.textContent = `${origin} · ${count} elem. · ${when}`;

    if (!rec.byAuditor.length) {
      el.auditorCards.innerHTML = '<div class="muted">Sin equipos auditados Grado C o D en este proyecto.</div>';
    } else {
      el.auditorCards.innerHTML = rec.byAuditor
        .map((a) => {
          const miss = a.missing > 0;
          return (
            `<div class="auditor-row ${miss ? 'has-missing' : ''}">` +
              `<span class="auditor-name" data-filter-aud="${escapeHtml(a.auditor)}" title="Filtrar por ${escapeHtml(a.auditor)}">${escapeHtml(a.auditor)}</span>` +
              `<div class="progress-track"><div class="progress-fill ${miss ? 'has-missing' : ''}" style="width:${a.completionPct}%"></div></div>` +
              `<span class="auditor-count ${miss ? 'count-miss' : 'count-ok'}">${a.covered}/${a.totalRequired}${miss ? ` (−${a.missing})` : ' ✓'}</span>` +
              (miss
                ? `<button type="button" class="btn btn-warn btn-xs" data-teams-aud="${escapeHtml(a.auditor)}">Teams</button>`
                : `<button type="button" class="btn btn-xs" data-filter-aud="${escapeHtml(a.auditor)}">Ver</button>`) +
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
          await copyText(Core.buildTeamsAlertMessage(rec, aud), `Alerta de ${aud} copiada para Teams`);
        });
      });
    }

    renderDetailSection(rec);
  }

  // ---------- Render: Tabla detallada C/D ----------
  function renderDetailSection(rec) {
    el.detailSection.hidden = false;
    const sum = rec.summary;

    const prevAud = state.auditorFilter;
    el.selectAuditorFilter.innerHTML =
      '<option value="">Todos los auditores</option>' +
      rec.byAuditor
        .map((a) => `<option value="${escapeHtml(a.auditor)}">${escapeHtml(a.auditor)}${a.missing ? ` (${a.missing} falt.)` : ''}</option>`)
        .join('');
    el.selectAuditorFilter.value = prevAud;

    const filters = [
      { id: 'all', label: `Todos (${sum.totalRequired})`, cls: '' },
      { id: 'missing', label: `Faltantes (${sum.missingCount})`, cls: 'chip-danger' },
      { id: 'other_uploader', label: `Otro usuario (${sum.otherUploaderCount})`, cls: 'chip-amber' },
      { id: 'ok', label: `OK (${sum.okCount})`, cls: 'chip-ok' },
      { id: 'Grade C', label: `C (${sum.gradeCCount})`, cls: '' },
      { id: 'Grade D', label: `D (${sum.gradeDCount})`, cls: '' },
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
        renderDetailSection(rec);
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
        '<tr><td colspan="7" style="text-align:center;color:#556684;padding:16px;">Sin coincidencias para los filtros actuales.</td></tr>';
      return;
    }

    el.detailTableBody.innerHTML = filtered
      .map((r) => {
        const trClass = r.checkStatus === 'missing' ? 'tr-missing' : r.checkStatus === 'other_uploader' ? 'tr-other' : '';
        const pill =
          r.checkStatus === 'missing'
            ? '<span class="pill-state pill-missing">FALTA</span>'
            : r.checkStatus === 'other_uploader'
              ? '<span class="pill-state pill-other">OTRO USUARIO</span>'
              : '<span class="pill-state pill-ok">OK</span>';
        const gradeCls = r.grade === 'Grade D' ? 'grade-d' : 'grade-c';

        let evHtml = '<span class="uploader-miss">Sin evidencia</span>';
        if (r.fileCount > 0) {
          const parts = [];
          if (r.photoCount > 0) parts.push(`${r.photoCount} ${r.photoCount === 1 ? 'foto' : 'fotos'}`);
          if (r.videoCount > 0) parts.push(`${r.videoCount} ${r.videoCount === 1 ? 'video' : 'videos'}`);
          if (r.otherCount > 0) parts.push(`${r.otherCount} arch.`);
          const summary = parts.join(' · ') || `${r.fileCount} arch.`;
          evHtml =
            `<details class="file-list-details">` +
              `<summary>${escapeHtml(summary)}</summary>` +
              `<ul>${r.files.map((f) => `<li>${escapeHtml(f.name)}</li>`).join('')}</ul>` +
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
            `<td><a class="unique-link" href="${escapeHtml(r.iinvisionUrl)}" target="_blank" rel="noopener noreferrer">${escapeHtml(r.unique)}</a></td>` +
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
          `<ul>${rec.subfolders.map((f) => `<li><strong>${escapeHtml(f.name)}</strong>${f.uploader ? ` — ${escapeHtml(f.uploader)}` : ''}</li>`).join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.extraInOneDrive.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Archivos en OneDrive que no son Grado C/D (${rec.extraInOneDrive.length} uniques)</summary>` +
          `<ul>${rec.extraInOneDrive
            .map((e) => `<li><strong>${escapeHtml(e.unique)}</strong> (${e.fileCount} arch.) — ${escapeHtml(e.reason)}</li>`)
            .join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.unnamedFiles.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Archivos sin código Unique de 11 dígitos (${rec.unnamedFiles.length})</summary>` +
          `<ul>${rec.unnamedFiles.map((f) => `<li><strong>${escapeHtml(f.name)}</strong>${f.uploader ? ` — ${escapeHtml(f.uploader)}` : ''}</li>`).join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.excludedItems && rec.excludedItems.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Excluidos automáticamente: BOS / accesorios no relevantes (${rec.excludedItems.length})</summary>` +
          `<ul>${rec.excludedItems
            .map((it) => `<li>${escapeHtml(it.unique)} · <strong>${escapeHtml(it.productType)}</strong>${it.grade ? ` (${escapeHtml(it.grade)})` : ''}</li>`)
            .join('')}</ul>` +
        `</details>`
      );
    }

    if (rec.unauditedItems.length > 0) {
      blocks.push(
        `<details class="extra-box">` +
          `<summary>Equipos sin auditar en el Excel (${rec.unauditedItems.length})</summary>` +
          `<ul>${rec.unauditedItems
            .map((it) => `<li><a class="unique-link" href="${escapeHtml(it.iinvisionUrl)}" target="_blank" rel="noopener noreferrer">${escapeHtml(it.unique)}</a> · ${escapeHtml(it.productType)} · ${escapeHtml(it.status || 'Sin estado')}</li>`)
            .join('')}</ul>` +
        `</details>`
      );
    }

    el.extraPanels.innerHTML = blocks.join('');
  }

  function renderAll() {
    renderHeader();
    renderPivot();
    renderVerificationPanel();
  }

  // ---------- Utilidades ----------
  async function copyText(text, okMsg) {
    try {
      await navigator.clipboard.writeText(text);
      showToast(okMsg || 'Copiado');
    } catch (_) {
      const ta = document.createElement('textarea');
      ta.value = text;
      document.body.append(ta);
      ta.select();
      document.execCommand('copy');
      ta.remove();
      showToast(okMsg || 'Copiado');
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

  // ---------- Eventos ----------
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
      showToast('Ingresa una URL válida de OneDrive (https://...)');
      return;
    }
    state.baseUrl = v;
    await storageSet({ [STORAGE_BASE_URL]: v });
    el.configPanel.hidden = true;
    renderVerificationPanel();
    showToast('Enlace base de OneDrive guardado');
  });
  el.btnRestoreConfig.addEventListener('click', async () => {
    state.baseUrl = Core.DEFAULT_ONEDRIVE_BASE_URL;
    el.inputBaseUrl.value = state.baseUrl;
    await storageSet({ [STORAGE_BASE_URL]: state.baseUrl });
    renderVerificationPanel();
    showToast('Enlace EPC restaurado');
  });

  el.btnPickExcel.addEventListener('click', (e) => {
    e.stopPropagation();
    el.fileExcel.click();
  });
  el.btnPickExcelTop.addEventListener('click', () => el.fileExcel.click());
  el.btnClearData.addEventListener('click', clearAllData);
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
    el.pivotCopyFeedback.hidden = true;
    renderPivot();
  });

  el.btnDownloadExcel.addEventListener('click', downloadProjectExcel);
  el.btnCopyPivotHtml.addEventListener('click', copyPivotHtmlForEmail);

  // Verificación silenciosa en segundo plano (sin abrir ventana encima)
  el.btnVerifyOneDrive.addEventListener('click', async () => {
    if (!state.dataset || state.scanning) return;
    const proj = state.dataset.primaryProject;
    const url = Core.buildProjectFolderUrl(state.baseUrl, proj);
    startScanAnimation(proj);
    const res = await sendBg({ type: 'START_ONEDRIVE_SCAN', projectId: proj, url });
    if (!res || !res.ok) {
      stopScanAnimation();
      showToast('No se pudo iniciar la comprobación en segundo plano.');
    }
  });

  el.btnFocusScanTab.addEventListener('click', () => {
    sendBg({ type: 'FOCUS_SCAN_TAB' });
  });

  el.btnCancelScan.addEventListener('click', async () => {
    await sendBg({ type: 'CANCEL_ONEDRIVE_SCAN' });
    stopScanAnimation();
    renderVerificationPanel();
    showToast('Comprobación cancelada');
  });

  el.btnPickLocalFolder.addEventListener('click', () => el.fileLocalFolder.click());
  el.fileLocalFolder.addEventListener('change', (e) => {
    const files = [...(e.target.files || [])];
    e.target.value = '';
    if (!files.length) return;
    stopScanAnimation();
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
    renderVerificationPanel();
    showToast(`${files.length} archivos leídos localmente`);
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
    showToast('CSV exportado');
  });

  // ---------- Escucha en vivo de progreso y resultado desde OneDrive ----------
  if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.onChanged) {
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area !== 'local') return;

      if (changes[PROGRESS_KEY] && changes[PROGRESS_KEY].newValue) {
        updateScanAnimation(changes[PROGRESS_KEY].newValue);
      }

      if (changes[LAST_SCAN_KEY] && changes[LAST_SCAN_KEY].newValue) {
        const incoming = changes[LAST_SCAN_KEY].newValue;
        if (!state.dataset) return;
        const proj = state.dataset.primaryProject;
        if (!proj || incoming.projectId === proj || incoming.projectId === 'CARPETA') {
          state.scan = { ...incoming, source: 'onedrive' };
          stopScanAnimation();
          renderVerificationPanel();
          showToast(`✓ OneDrive verificado (${(incoming.items || []).length} elementos)`);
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
