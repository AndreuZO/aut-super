// Controlador del tablero Aut Super (dashboard.html) v0.7.0.
// Interfaz clara, sobria y descansada con revisión automática en 1 clic desde iinvision,
// tabla dinámica nativa en Excel (TAB 1 + TAB2), verificación en OneDrive y avisos en Teams.
(() => {
  'use strict';

  const Xlsx = window.AutSuperXlsx;
  const XlsxWriter = window.AutSuperXlsxWriter;
  const Core = window.AutSuperCore;
  const IinvisionDom = window.AutSuperIinvisionDom;

  const STORAGE_BASE_URL = 'autSuperBaseUrl';
  const STORAGE_TEAMS_DIR = 'autSuperTeamsDirectory';
  const PROGRESS_KEY = 'autSuperScanProgress';
  const SCANS_KEY = 'autSuperScans';
  const LAST_SCAN_KEY = 'autSuperLastScan';
  const PENDING_IINVISION_KEY = 'autSuperPendingIinvision';
  const IINVISION_PROGRESS_KEY = 'autSuperIinvisionProgress';
  const IINVISION_RESULT_KEY = 'autSuperIinvisionResult';

  const state = {
    baseUrl: Core.DEFAULT_ONEDRIVE_BASE_URL,
    teamsDirectory: { ...Core.DEFAULT_TEAMS_DIRECTORY },
    pendingTeamsModal: null,
    fileName: '',
    sheetName: '',
    rawRows: null,
    dataset: null,
    selectedProductTypes: null, // null = equipos válidos (sin BOS ni accesorios)
    showAuditorsInPivot: false,
    extractingIinvision: false,
    extractingProjectId: '',
    scanning: false,
    scan: null,
    reconciliation: null,
    statusFilter: 'all',
    auditorFilter: '',
    searchText: '',
  };

  let toastTimer = null;
  let slowScanTimer = null;
  let slowIinvisionTimer = null;
  let lastProcessedIinvisionTs = 0;

  const $ = (id) => document.getElementById(id);

  const el = {
    projectBadge: $('projectBadge'),
    heroSubtitle: $('heroSubtitle'),
    quickReviewForm: $('quickReviewForm'),
    inputProjectTop: $('inputProjectTop'),
    btnAutoReviewTop: $('btnAutoReviewTop'),
    btnPickExcelTop: $('btnPickExcelTop'),
    btnClearData: $('btnClearData'),
    btnToggleConfig: $('btnToggleConfig'),
    configPanel: $('configPanel'),
    btnCloseConfig: $('btnCloseConfig'),
    inputBaseUrl: $('inputBaseUrl'),
    btnSaveConfig: $('btnSaveConfig'),
    btnRestoreConfig: $('btnRestoreConfig'),
    btnPickLocalFolder: $('btnPickLocalFolder'),
    inputTeamsAuditor: $('inputTeamsAuditor'),
    inputTeamsEmail: $('inputTeamsEmail'),
    btnAddTeamsUser: $('btnAddTeamsUser'),
    teamsDirList: $('teamsDirList'),

    fileExcel: $('fileExcel'),
    fileLocalFolder: $('fileLocalFolder'),
    autoReviewBox: $('autoReviewBox'),
    autoReviewTitle: $('autoReviewTitle'),
    autoReviewSub: $('autoReviewSub'),
    autoReviewBar: $('autoReviewBar'),
    btnFocusIinvisionTab: $('btnFocusIinvisionTab'),
    btnCancelAutoReview: $('btnCancelAutoReview'),
    autoReviewError: $('autoReviewError'),
    emptyState: $('emptyState'),
    autoReviewForm: $('autoReviewForm'),
    inputProjectNumber: $('inputProjectNumber'),
    btnAutoReview: $('btnAutoReview'),
    labelAutoReview: $('labelAutoReview'),
    dropZone: $('dropZone'),
    btnPickExcel: $('btnPickExcel'),
    importError: $('importError'),

    workspace: $('workspace'),

    btnToggleAuditors: $('btnToggleAuditors'),
    labelToggleAuditors: $('labelToggleAuditors'),
    typeComboWrap: $('typeComboWrap'),
    btnTypeCombo: $('btnTypeCombo'),
    typeComboLabel: $('typeComboLabel'),
    typeComboMenu: $('typeComboMenu'),
    typeComboList: $('typeComboList'),
    btnComboDefault: $('btnComboDefault'),
    btnComboAll: $('btnComboAll'),
    pivotTableContainer: $('pivotTableContainer'),
    btnCopyPivotHtml: $('btnCopyPivotHtml'),
    btnDownloadExcel: $('btnDownloadExcel'),
    pivotCopyFeedback: $('pivotCopyFeedback'),

    targetFolderLabel: $('targetFolderLabel'),
    linkOpenOneDrive: $('linkOpenOneDrive'),
    btnVerifyOneDrive: $('btnVerifyOneDrive'),
    labelVerifyOneDrive: $('labelVerifyOneDrive'),
    scanAnimBox: $('scanAnimBox'),
    scanAnimTitle: $('scanAnimTitle'),
    scanAnimSub: $('scanAnimSub'),
    scanAnimBar: $('scanAnimBar'),
    btnFocusScanTab: $('btnFocusScanTab'),
    btnCancelScan: $('btnCancelScan'),
    oneDriveNotice: $('oneDriveNotice'),
    kpiGrid: $('kpiGrid'),
    extraNoticeBanner: $('extraNoticeBanner'),
    otherUploaderBanner: $('otherUploaderBanner'),
    auditorSection: $('auditorSection'),
    scanMetaTime: $('scanMetaTime'),
    auditorCards: $('auditorCards'),
    preScanPrompt: $('preScanPrompt'),
    preScanCount: $('preScanCount'),

    detailSection: $('detailSection'),
    selectStatusFilter: $('selectStatusFilter'),
    selectAuditorFilter: $('selectAuditorFilter'),
    inputSearch: $('inputSearch'),
    btnCopyTeamsAll: $('btnCopyTeamsAll'),
    btnExportCsv: $('btnExportCsv'),
    detailTableBody: $('detailTableBody'),
    extraPanels: $('extraPanels'),
    teamsModal: $('teamsModal'),
    teamsModalTitle: $('teamsModalTitle'),
    teamsModalDesc: $('teamsModalDesc'),
    inputTeamsModalEmail: $('inputTeamsModalEmail'),
    teamsModalError: $('teamsModalError'),
    btnTeamsModalClose: $('btnTeamsModalClose'),
    btnTeamsModalCopyOnly: $('btnTeamsModalCopyOnly'),
    btnTeamsModalSave: $('btnTeamsModalSave'),
    toastGlobal: $('toastGlobal'),
  };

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
      return new Date(ts).toLocaleTimeString('es-PE', { hour: '2-digit', minute: '2-digit' });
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

  async function storageRemove(keys) {
    if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.local) {
      return chrome.storage.local.remove(keys);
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

  function closeTypeCombo() {
    el.typeComboMenu.hidden = true;
    el.btnTypeCombo.setAttribute('aria-expanded', 'false');
  }

  async function triggerOneDriveScan(proj) {
    if (!state.dataset || state.scanning) return false;
    const projectId = proj || state.dataset.primaryProject;
    const url = Core.buildProjectFolderUrl(state.baseUrl, projectId);
    startScanAnimation(projectId);
    const res = await sendBg({ type: 'START_ONEDRIVE_SCAN', projectId, url });
    if (!res || !res.ok) {
      stopScanAnimation();
      showToast('No se pudo iniciar la comprobación en OneDrive.');
      return false;
    }
    return true;
  }

  // ---------- Carga compartida de filas iinvision (manual o extracción automática) ----------
  async function loadParsedRows({ rows, fileName, sheetName, autoVerifyOneDrive = false }) {
    const dataset = Core.normalizeIinvisionRows(rows);
    if (!dataset.items.length) {
      throw new Error('No se encontraron equipos con código Unique válido en el archivo.');
    }

    if (state.scanning) {
      await sendBg({ type: 'CANCEL_ONEDRIVE_SCAN' });
    }
    stopScanAnimation();
    closeTypeCombo();
    el.autoReviewError.hidden = true;
    el.importError.hidden = true;
    state.fileName = fileName || 'Items.xlsx';
    state.sheetName = sheetName || 'Hoja1';
    state.rawRows = rows;
    state.dataset = dataset;
    state.selectedProductTypes = null;
    state.statusFilter = 'all';
    state.auditorFilter = '';
    state.searchText = '';
    state.scan = null;
    state.reconciliation = null;
    el.inputSearch.value = '';
    el.pivotCopyFeedback.hidden = true;

    if (!autoVerifyOneDrive) {
      // En carga manual, reutilizar un escaneo guardado reciente (< 2 horas) si existe
      const saved = await storageGet([SCANS_KEY]);
      const scans = (saved && saved[SCANS_KEY]) || {};
      const cached = dataset.primaryProject ? scans[dataset.primaryProject] : null;
      if (cached && cached.scannedAt && Date.now() - cached.scannedAt < 2 * 60 * 60 * 1000) {
        state.scan = { ...cached, source: 'onedrive' };
      }
    }

    renderAll();

    const hasEvidenceTargets = dataset.items.some((i) => i.requiresEvidence);
    if (autoVerifyOneDrive) {
      if (hasEvidenceTargets) {
        showToast(`Proyecto ${dataset.primaryProject || '—'} extraído — comprobando OneDrive…`);
        await triggerOneDriveScan(dataset.primaryProject);
      } else {
        showToast(`Proyecto ${dataset.primaryProject || '—'} listo — sin equipos Grado C ni D`);
      }
    } else {
      showToast(`Proyecto ${dataset.primaryProject || '—'} cargado`);
    }
  }

  // ---------- Importación manual de Excel (.xlsx / .csv) ----------
  async function handleExcelFile(file) {
    if (!file) return;
    el.importError.hidden = true;
    el.autoReviewError.hidden = true;
    try {
      const lower = (file.name || '').toLowerCase();
      let rows;
      let sheetName = 'CSV';
      if (lower.endsWith('.xlsx')) {
        const buf = await file.arrayBuffer();
        const parsed = await Xlsx.parseXlsx(buf);
        rows = parsed.rows;
        sheetName = parsed.sheetName;
      } else if (lower.endsWith('.xls')) {
        throw new Error('Formato Excel antiguo (.xls). Guárdalo como .xlsx desde Excel o expórtalo directo desde iinvision.');
      } else if (lower.endsWith('.csv') || lower.endsWith('.tsv') || lower.endsWith('.txt')) {
        const text = await file.text();
        rows = Xlsx.parseDelimitedText(text);
      } else {
        throw new Error('Formato no compatible. Selecciona un archivo .xlsx o .csv descargado de iinvision.');
      }

      await loadParsedRows({ rows, fileName: file.name, sheetName, autoVerifyOneDrive: false });
    } catch (err) {
      const msg = `No se pudo leer el archivo: ${err && err.message ? err.message : err}`;
      el.importError.textContent = msg;
      el.importError.hidden = false;
      showToast(msg);
    }
  }

  // ---------- Revisión automática en 1 clic desde iinvision ----------
  function resetSlowIinvisionTimer(timeoutMs = 20000) {
    clearTimeout(slowIinvisionTimer);
    slowIinvisionTimer = setTimeout(() => {
      if (!state.extractingIinvision) return;
      el.autoReviewSub.textContent = 'Si iinvision pidió iniciar sesión, ábrelo aquí:';
      el.btnFocusIinvisionTab.hidden = false;
    }, timeoutMs);
  }

  function startIinvisionAnimation(projectId) {
    state.extractingIinvision = true;
    state.extractingProjectId = projectId;
    el.btnAutoReview.disabled = true;
    el.btnAutoReviewTop.disabled = true;
    el.labelAutoReview.textContent = 'Extrayendo…';
    el.autoReviewError.hidden = true;
    el.importError.hidden = true;
    el.autoReviewBox.hidden = false;
    el.btnFocusIinvisionTab.hidden = true;
    el.autoReviewTitle.textContent = `Extrayendo proyecto ${projectId} desde iinvision…`;
    el.autoReviewSub.textContent = 'Abriendo iinvision, buscando equipos y capturando el Excel automáticamente…';
    el.autoReviewBar.style.width = '14%';
    resetSlowIinvisionTimer(20000);
  }

  function updateIinvisionAnimation(prog) {
    if (!state.extractingIinvision || !prog) return;
    if (prog.phase === 'closed') {
      stopIinvisionAnimation();
      showToast('Se cerró la pestaña de iinvision antes de terminar.');
      return;
    }
    const pct = Math.max(12, Math.min(96, prog.pct || 20));
    el.autoReviewBar.style.width = `${pct}%`;
    if (prog.detail) {
      el.autoReviewSub.textContent = prog.detail;
    }
    if (prog.phase === 'login_required') {
      el.btnFocusIinvisionTab.hidden = false;
      clearTimeout(slowIinvisionTimer);
    } else {
      el.btnFocusIinvisionTab.hidden = true;
      resetSlowIinvisionTimer(26000);
    }
  }

  function stopIinvisionAnimation() {
    state.extractingIinvision = false;
    state.extractingProjectId = '';
    clearTimeout(slowIinvisionTimer);
    el.btnAutoReview.disabled = false;
    el.btnAutoReviewTop.disabled = false;
    el.labelAutoReview.textContent = 'Revisar proyecto';
    el.autoReviewBox.hidden = true;
    el.btnFocusIinvisionTab.hidden = true;
  }

  async function startAutoProjectReview(rawInput, sourceInputEl) {
    if (state.extractingIinvision) return;
    const projectId = IinvisionDom ? IinvisionDom.normalizeProjectInput(rawInput) : String(rawInput || '').trim();
    if (!projectId) {
      if (IinvisionDom && IinvisionDom.looksLikeUniqueInsteadOfProject(rawInput)) {
        showToast('Eso parece un código Unique (11 dígitos); ingresa solo el número de proyecto (ej. 1195581)');
      } else {
        showToast('Ingresa un número de proyecto válido (ej. 1195581)');
      }
      if (sourceInputEl) sourceInputEl.focus();
      return;
    }

    if (state.scanning) {
      await sendBg({ type: 'CANCEL_ONEDRIVE_SCAN' });
      stopScanAnimation();
    }

    el.inputProjectNumber.value = projectId;
    el.inputProjectTop.value = '';
    startIinvisionAnimation(projectId);

    const res = await sendBg({
      type: 'START_IINVISION_REVIEW',
      projectId,
      autoVerifyOneDrive: true,
    });
    if (!res || !res.ok) {
      stopIinvisionAnimation();
      const errMsg = 'No se pudo abrir iinvision para revisar el proyecto.';
      el.autoReviewError.textContent = errMsg;
      el.autoReviewError.hidden = false;
      showToast(errMsg);
    }
  }

  async function applyIncomingIinvisionResult(result) {
    if (!result) return false;
    const ts = result.completedAt || 0;
    if (ts && ts === lastProcessedIinvisionTs) return false;
    lastProcessedIinvisionTs = ts || Date.now();

    // Limpiar inmediatamente del storage local para no acumular bytes innecesarios
    await storageRemove([IINVISION_RESULT_KEY]);
    stopIinvisionAnimation();

    if (!result.ok) {
      const msg = result.error || 'No se pudo extraer el Excel desde iinvision.';
      el.autoReviewError.textContent = msg;
      el.autoReviewError.hidden = false;
      showToast(msg);
      return true;
    }

    try {
      const bytes = IinvisionDom.dataUrlToUint8Array(result.dataUrl);
      const parsed = await Xlsx.parseXlsx(bytes.buffer);
      await loadParsedRows({
        rows: parsed.rows,
        fileName: result.fileName || `Items_${result.projectId || 'proyecto'}.xlsx`,
        sheetName: parsed.sheetName,
        autoVerifyOneDrive: true,
      });
      return true;
    } catch (err) {
      const msg = `No se pudo leer el Excel capturado de iinvision: ${err && err.message ? err.message : err}`;
      el.autoReviewError.textContent = msg;
      el.autoReviewError.hidden = false;
      showToast(msg);
      return true;
    }
  }

  // ---------- Render: Header limpio ----------
  function renderHeader() {
    if (!state.dataset) {
      el.projectBadge.hidden = true;
      el.quickReviewForm.hidden = true;
      el.btnPickExcelTop.hidden = true;
      el.btnClearData.hidden = true;
      el.heroSubtitle.textContent = 'Auditoría iinvision · Tabla dinámica y verificación de fotos en OneDrive';
      el.emptyState.hidden = false;
      el.workspace.hidden = true;
      return;
    }

    const ds = state.dataset;
    el.projectBadge.textContent = `Proyecto ${ds.primaryProject || '—'}`;
    el.projectBadge.hidden = false;
    el.quickReviewForm.hidden = false;
    el.btnPickExcelTop.hidden = false;
    el.btnClearData.hidden = false;
    const subParts = [ds.client, ds.locationName].filter(Boolean);
    el.heroSubtitle.textContent = subParts.length ? subParts.join(' · ') : state.fileName;

    el.emptyState.hidden = true;
    el.workspace.hidden = false;
  }

  // ---------- Render: Tabla Dinámica + Combo Box de Tipo de equipo ----------
  function getCurrentPivot() {
    if (!state.dataset) return null;
    const hasRelevant = state.dataset.items.some((i) => !i.isExcluded);
    return Core.buildPivotTable(state.dataset.items, {
      productTypes: state.selectedProductTypes,
      includeExcluded: !hasRelevant,
    });
  }

  function buildPivotTsv(pivot) {
    const lines = ['Etiquetas de fila\tCuenta de Único'];
    for (const proj of pivot.projects) {
      lines.push(`${proj.project}\t${proj.total}`);
      for (const gr of proj.grades) {
        const gradeLabel = gr.grade === '(Sin grado)' ? '(en blanco)' : gr.grade;
        lines.push(`   ${gradeLabel}\t${gr.total}`);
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

    el.labelToggleAuditors.textContent = state.showAuditorsInPivot ? 'Ocultar auditores' : 'Ver auditores';

    const nonExcludedTypes = pivot.productTypes.filter((p) => !p.excluded).map((p) => p.name);
    const defaultTypes = nonExcludedTypes.length ? nonExcludedTypes : pivot.productTypes.map((p) => p.name);
    const activeTypes = state.selectedProductTypes || defaultTypes;
    const activeSet = new Set(activeTypes);

    // Texto claro del combo box
    if (activeTypes.length === 1) {
      el.typeComboLabel.textContent = `${activeTypes[0]} (${pivot.grandTotal})`;
    } else if (!state.selectedProductTypes && nonExcludedTypes.length > 0 && pivot.excludedCount > 0) {
      el.typeComboLabel.textContent = `Equipos válidos (${pivot.grandTotal})`;
    } else if (activeTypes.length === pivot.productTypes.length) {
      el.typeComboLabel.textContent = `Todos los tipos (${pivot.grandTotal})`;
    } else {
      el.typeComboLabel.textContent = `${activeTypes.length} tipos seleccionados (${pivot.grandTotal})`;
    }

    // Opciones con checkboxes cómodos dentro del menú desplegable
    el.typeComboList.innerHTML = pivot.productTypes
      .map((pt) => {
        const checked = activeSet.has(pt.name) ? 'checked' : '';
        const tag = pt.excluded ? '<span class="combo-item-tag">excluido</span>' : '';
        return (
          `<label class="combo-item">` +
            `<input type="checkbox" value="${escapeHtml(pt.name)}" ${checked}>` +
            `<span class="combo-item-name">${escapeHtml(pt.name)}</span>` +
            `${tag}` +
            `<span class="combo-item-count">${pt.count}</span>` +
          `</label>`
        );
      })
      .join('');

    el.typeComboList.querySelectorAll('input[type="checkbox"]').forEach((chk) => {
      chk.addEventListener('change', () => {
        const checkedVals = [...el.typeComboList.querySelectorAll('input[type="checkbox"]:checked')].map((x) => x.value);
        if (!checkedVals.length) {
          // Evitar dejar 0 seleccionados: restaurar el clic
          chk.checked = true;
          showToast('Debe quedar al menos un tipo de equipo seleccionado');
          return;
        }
        // Si coincide exactamente con los equipos válidos por defecto, volver a null
        const sameAsDefault =
          checkedVals.length === defaultTypes.length && defaultTypes.every((t) => checkedVals.includes(t));
        state.selectedProductTypes = sameAsDefault ? null : checkedVals;
        el.pivotCopyFeedback.hidden = true;
        renderPivot();
      });
    });

    // Tabla vista previa estilo Excel
    const rowsHtml = [];
    for (const proj of pivot.projects) {
      rowsHtml.push(`<tr class="row-project"><td>${escapeHtml(proj.project)}</td><td class="num">${proj.total}</td></tr>`);
      for (const gr of proj.grades) {
        const gradeLabel = gr.grade === '(Sin grado)' ? '(en blanco)' : gr.grade;
        rowsHtml.push(`<tr class="row-grade"><td>${escapeHtml(gradeLabel)}</td><td class="num">${gr.total}</td></tr>`);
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
   * Copia la tabla dinámica en formato HTML nativo de Excel para pegar directo con Ctrl+V en el correo.
   * Usa el evento síncrono `copy` con DataTransfer.setData('text/html', html) como método principal
   * para evitar que el sanitizador de Chrome (`navigator.clipboard.write`) elimine ProgId=Excel.Sheet y estilos mso-*.
   */
  async function copyPivotHtmlForEmail() {
    const pivot = getCurrentPivot();
    if (!pivot) return;
    const html = Core.buildPivotEmailHtml(pivot, { showAuditors: state.showAuditorsInPivot });
    const tsv = buildPivotTsv(pivot);

    let copied = false;
    const onCopy = (e) => {
      if (!e.clipboardData) return;
      e.preventDefault();
      e.clipboardData.setData('text/html', html);
      e.clipboardData.setData('text/plain', tsv);
      copied = true;
    };

    document.addEventListener('copy', onCopy, { once: true });
    try {
      const sel = window.getSelection();
      let tempNode = null;
      if (!sel || sel.isCollapsed) {
        tempNode = document.createElement('span');
        tempNode.textContent = '.';
        tempNode.style.cssText = 'position:fixed;left:-9999px;top:0;opacity:0;';
        document.body.append(tempNode);
        const range = document.createRange();
        range.selectNodeContents(tempNode);
        if (sel) {
          sel.removeAllRanges();
          sel.addRange(range);
        }
      }
      document.execCommand('copy');
      if (tempNode) {
        if (sel) sel.removeAllRanges();
        tempNode.remove();
      }
    } catch (_) {
      // fallback abajo
    } finally {
      document.removeEventListener('copy', onCopy);
    }

    if (!copied) {
      try {
        if (navigator.clipboard && typeof ClipboardItem === 'function') {
          await navigator.clipboard.write([
            new ClipboardItem({
              'text/html': new Blob([html], { type: 'text/html' }),
              'text/plain': new Blob([tsv], { type: 'text/plain' }),
            }),
          ]);
          copied = true;
        }
      } catch (_) {
        // último respaldo DOM
      }
    }

    if (!copied) {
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

    el.pivotCopyFeedback.textContent = '✓ Tabla copiada — pega con Ctrl+V directamente en tu correo.';
    el.pivotCopyFeedback.hidden = false;
    showToast('Tabla copiada para correo');
  }

  /**
   * Genera y descarga el archivo "<proyecto>.xlsx" con Tabla Dinámica real en TAB 1 y datos completos en TAB2.
   */
  async function downloadProjectExcel() {
    if (!state.dataset || !XlsxWriter) return;
    const pivot = getCurrentPivot();
    if (!pivot) return;

    const nonExcluded = pivot.productTypes.filter((p) => !p.excluded).map((p) => p.name);
    const allowedProductTypes = state.selectedProductTypes
      ? state.selectedProductTypes
      : (nonExcluded.length ? nonExcluded : pivot.productTypes.map((p) => p.name));

    el.btnDownloadExcel.disabled = true;
    try {
      const bytes = await XlsxWriter.createProjectWorkbook({
        rawRows: state.rawRows || [],
        allowedProductTypes,
        showAuditors: state.showAuditorsInPivot,
      });
      const proj = (state.dataset.primaryProject || 'proyecto').replace(/[^\w-]/g, '');
      const filename = `${proj}.xlsx`;
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      downloadBlob(blob, filename);
      showToast(`Excel descargado: ${filename}`);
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
    if (state.extractingIinvision) {
      await sendBg({ type: 'CANCEL_IINVISION_REVIEW' });
    }
    if (state.scanning) {
      await sendBg({ type: 'CANCEL_ONEDRIVE_SCAN' });
    }
    stopIinvisionAnimation();
    stopScanAnimation();
    closeTypeCombo();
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
    el.inputProjectNumber.value = '';
    el.inputProjectTop.value = '';
    el.importError.hidden = true;
    el.autoReviewError.hidden = true;
    el.pivotCopyFeedback.hidden = true;
    renderAll();
    el.inputProjectNumber.focus();
    showToast('Pantalla limpiada');
  }

  // ---------- Verificación silenciosa en OneDrive ----------
  let lastScanCount = 0;

  function resetSlowScanTimer(timeoutMs = 18000) {
    clearTimeout(slowScanTimer);
    slowScanTimer = setTimeout(() => {
      if (!state.scanning) return;
      el.scanAnimSub.textContent = 'Si OneDrive pidió iniciar sesión, ábrelo aquí:';
      el.btnFocusScanTab.hidden = false;
    }, timeoutMs);
  }

  function startScanAnimation(proj) {
    state.scanning = true;
    lastScanCount = 0;
    el.btnVerifyOneDrive.disabled = true;
    el.labelVerifyOneDrive.textContent = 'Comprobando…';
    el.scanAnimBox.hidden = false;
    el.preScanPrompt.hidden = true;
    el.oneDriveNotice.hidden = true;
    el.btnFocusScanTab.hidden = true;
    el.scanAnimTitle.textContent = `Comprobando carpeta ${proj} en OneDrive…`;
    el.scanAnimSub.textContent = 'Leyendo todos los archivos en OneDrive… volverá aquí automáticamente al terminar.';
    el.scanAnimBar.style.width = '18%';
    resetSlowScanTimer(18000);
  }

  function updateScanAnimation(prog) {
    if (!state.scanning || !prog) return;
    if (prog.phase === 'closed') {
      stopScanAnimation();
      renderVerificationPanel();
      showToast('Se cerró la pestaña de OneDrive antes de terminar.');
      return;
    }
    if (prog.phase === 'error') {
      stopScanAnimation();
      renderVerificationPanel();
      const errMsg = prog.error || 'No se pudo completar la verificación en OneDrive.';
      el.oneDriveNotice.className = 'banner banner-err';
      el.oneDriveNotice.textContent = errMsg;
      el.oneDriveNotice.hidden = false;
      showToast(errMsg);
      return;
    }
    const pct = Math.max(18, Math.min(96, prog.pct || 25));
    el.scanAnimBar.style.width = `${pct}%`;

    if (prog.phase === 'waking') {
      el.btnFocusScanTab.hidden = true;
      el.scanAnimSub.textContent = 'Carpeta grande (+30 archivos): cargando todos los lotes de OneDrive…';
      resetSlowScanTimer(22000);
      return;
    }

    if (prog.count > 0) {
      el.scanAnimSub.textContent = `${prog.count} archivos revisados…`;
      if (prog.count > lastScanCount) {
        lastScanCount = prog.count;
        el.btnFocusScanTab.hidden = true;
        resetSlowScanTimer(20000);
      }
    }
  }

  function stopScanAnimation() {
    state.scanning = false;
    lastScanCount = 0;
    clearTimeout(slowScanTimer);
    el.btnVerifyOneDrive.disabled = false;
    el.labelVerifyOneDrive.textContent = state.scan ? 'Volver a verificar' : 'Verificar en OneDrive';
    el.scanAnimBox.hidden = true;
    el.btnFocusScanTab.hidden = true;
  }

  // ---------- Render: Panel OneDrive + 3 KPIs claros + Auditores ----------
  function renderVerificationPanel() {
    if (!state.dataset) return;
    const proj = state.dataset.primaryProject;
    const folderUrl = Core.buildProjectFolderUrl(state.baseUrl, proj);
    el.targetFolderLabel.innerHTML = `Carpeta del proyecto: <strong>${escapeHtml(proj || '—')}</strong>`;
    el.linkOpenOneDrive.href = folderUrl;

    const reqItems = state.dataset.items.filter((i) => i.requiresEvidence);
    const cCount = reqItems.filter((i) => i.grade === 'Grade C').length;
    const dCount = reqItems.filter((i) => i.grade === 'Grade D').length;
    el.preScanCount.textContent = String(reqItems.length);

    if (!state.scan) {
      el.labelVerifyOneDrive.textContent = state.scanning ? 'Comprobando…' : 'Verificar en OneDrive';
      el.oneDriveNotice.hidden = true;
      el.extraNoticeBanner.hidden = true;
      el.otherUploaderBanner.hidden = true;
      el.auditorSection.hidden = true;
      el.detailSection.hidden = true;
      el.preScanPrompt.hidden = state.scanning;
      if (reqItems.length === 0) {
        el.preScanPrompt.innerHTML =
          '✓ Este proyecto <strong>no tiene equipos Grado C ni D</strong> — no requiere fotos en OneDrive.';
      } else {
        el.preScanPrompt.innerHTML =
          `Haz clic en <strong>Verificar en OneDrive</strong> para revisar los <strong>${reqItems.length}</strong> equipos Grado C y D; al terminar volverá aquí automáticamente.`;
      }
      el.kpiGrid.innerHTML =
        `<div class="kpi-mini"><div class="kpi-mini-label">Grado C y D</div><div class="kpi-mini-val">${reqItems.length}</div><div class="kpi-mini-sub">C: ${cCount} · D: ${dCount}</div></div>` +
        `<div class="kpi-mini"><div class="kpi-mini-label">Subidos</div><div class="kpi-mini-val">${reqItems.length === 0 ? '0' : '—'}</div><div class="kpi-mini-sub">${reqItems.length === 0 ? 'No requiere' : 'Sin revisar'}</div></div>` +
        `<div class="kpi-mini ${reqItems.length === 0 ? 'kpi-ok' : ''}"><div class="kpi-mini-label">Faltan subir</div><div class="kpi-mini-val">${reqItems.length === 0 ? '0' : '—'}</div><div class="kpi-mini-sub">${reqItems.length === 0 ? 'Sin pendientes' : 'Sin revisar'}</div></div>`;
      return;
    }

    el.preScanPrompt.hidden = true;
    const s = state.scan;
    const count = (s.items || []).length;
    const when = formatTime(s.scannedAt);

    if (s.folderState === 'not_found') {
      el.oneDriveNotice.className = 'banner banner-err';
      el.oneDriveNotice.textContent = `No se encontró la carpeta "${proj}" en OneDrive.`;
      el.oneDriveNotice.hidden = false;
    } else if (s.folderState === 'empty' || count === 0) {
      el.oneDriveNotice.className = 'banner banner-warn';
      el.oneDriveNotice.textContent = `La carpeta "${proj}" existe pero todavía no tiene fotos subidas.`;
      el.oneDriveNotice.hidden = false;
    } else {
      el.oneDriveNotice.hidden = true;
    }

    const rec = Core.reconcileEvidence(state.dataset.items, s.items || [], { projectId: proj });
    state.reconciliation = rec;
    const sum = rec.summary;

    const subidosSub =
      sum.totalOneDriveUniques > sum.coveredCount
        ? `${sum.completionPct}% · ${sum.totalOneDriveUniques} en carpeta`
        : `${sum.completionPct}% completo`;

    // Solo 3 indicadores principales grandes y descansados
    el.kpiGrid.innerHTML =
      `<div class="kpi-mini">` +
        `<div class="kpi-mini-label">Grado C y D</div>` +
        `<div class="kpi-mini-val">${sum.totalRequired}</div>` +
        `<div class="kpi-mini-sub">Grade C: ${sum.gradeCCount} · Grade D: ${sum.gradeDCount}</div>` +
      `</div>` +
      `<div class="kpi-mini kpi-ok">` +
        `<div class="kpi-mini-label">Subidos</div>` +
        `<div class="kpi-mini-val">${sum.coveredCount}</div>` +
        `<div class="kpi-mini-sub">${escapeHtml(subidosSub)}</div>` +
      `</div>` +
      `<div class="kpi-mini ${sum.missingCount > 0 ? 'kpi-danger' : 'kpi-ok'}">` +
        `<div class="kpi-mini-label">${sum.missingCount > 0 ? 'Faltan subir' : 'Todo completo'}</div>` +
        `<div class="kpi-mini-val">${sum.missingCount}</div>` +
        `<div class="kpi-mini-sub">${sum.missingCount > 0 ? 'Revisar abajo' : 'Sin pendientes'}</div>` +
      `</div>`;

    renderExtraNoticeBanner(rec);

    if (sum.otherUploaderCount > 0) {
      el.otherUploaderBanner.textContent =
        `Aviso: ${sum.otherUploaderCount} ${sum.otherUploaderCount === 1 ? 'equipo fue subido' : 'equipos fueron subidos'} por otra persona distinta al auditor (están cubiertos).`;
      el.otherUploaderBanner.hidden = false;
    } else {
      el.otherUploaderBanner.hidden = true;
    }

    el.auditorSection.hidden = false;
    el.scanMetaTime.textContent = when ? `Actualizado a las ${when}` : '';

    renderAuditorCards(rec);
    renderDetailSection(rec);
  }

  function renderAuditorCards(rec) {
    if (!rec || !rec.byAuditor.length) {
      el.auditorCards.innerHTML = '<div class="muted">Este proyecto no tiene equipos Grado C o D.</div>';
      return;
    }
    el.auditorCards.innerHTML = rec.byAuditor
      .map((a) => {
        const miss = a.missing > 0;
        const mappedEmail = Core.lookupAuditorTeamsUser(a.auditor, state.teamsDirectory);
        const btnTitle = mappedEmail
          ? `Abrir chat de ${a.auditor} (${mappedEmail}) en Teams con el aviso listo`
          : `Vincular chat de Teams de ${a.auditor} y abrir con el aviso listo`;
        return (
          `<div class="auditor-row ${miss ? 'has-missing' : ''}">` +
            `<span class="auditor-name" data-filter-aud="${escapeHtml(a.auditor)}" title="Filtrar por ${escapeHtml(a.auditor)}">${escapeHtml(a.auditor)}</span>` +
            `<div class="progress-track"><div class="progress-fill ${miss ? 'has-missing' : ''}" style="width:${a.completionPct}%"></div></div>` +
            `<span class="auditor-count ${miss ? 'count-miss' : 'count-ok'}">${miss ? `Faltan ${a.missing}` : 'Completo ✓'}</span>` +
            (miss
              ? `<button type="button" class="btn btn-teams btn-xs" data-teams-aud="${escapeHtml(a.auditor)}" title="${escapeHtml(btnTitle)}">` +
                  `<svg class="ic" viewBox="0 0 24 24" fill="none" aria-hidden="true"><rect x="2.5" y="4" width="13" height="16" rx="2.5" fill="rgba(255,255,255,.2)" stroke="currentColor" stroke-width="1.8"/><path d="M6.5 9h5M9 9v6" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><circle cx="18.5" cy="9.5" r="2.2" fill="currentColor"/><path d="M16 14h4a2 2 0 0 1 2 2v2.5a1.5 1.5 0 0 1-1.5 1.5H16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>` +
                  `<span>Abrir en Teams</span>` +
                `</button>`
              : `<button type="button" class="btn btn-xs" data-filter-aud="${escapeHtml(a.auditor)}">Ver</button>`) +
          `</div>`
        );
      })
      .join('');
  }

  // ---------- Render: Detalle con Combo Boxes y 5 columnas limpias ----------
  function renderDetailSection(rec) {
    el.detailSection.hidden = false;
    const sum = rec.summary;

    const prevStatus = state.statusFilter;
    el.selectStatusFilter.innerHTML =
      `<option value="all">Todos (${sum.totalRequired})</option>` +
      `<option value="missing">Faltan subir (${sum.missingCount})</option>` +
      `<option value="other_uploader">Subido por otro usuario (${sum.otherUploaderCount})</option>` +
      `<option value="ok">Completos OK (${sum.okCount})</option>` +
      `<option value="Grade C">Solo Grade C (${sum.gradeCCount})</option>` +
      `<option value="Grade D">Solo Grade D (${sum.gradeDCount})</option>`;
    el.selectStatusFilter.value = prevStatus;

    const prevAud = state.auditorFilter;
    el.selectAuditorFilter.innerHTML =
      '<option value="">Todos los auditores</option>' +
      rec.byAuditor
        .map((a) => `<option value="${escapeHtml(a.auditor)}">${escapeHtml(a.auditor)}${a.missing ? ` (faltan ${a.missing})` : ''}</option>`)
        .join('');
    el.selectAuditorFilter.value = prevAud;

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
        if (r._searchIndex === undefined) {
          r._searchIndex = Core.normalizeText(
            [r.unique, r.model, r.serial, r.auditor, ...r.uploaders, ...r.files.map((f) => f.name)].join(' ')
          );
        }
        if (!r._searchIndex.includes(q)) return false;
      }
      return true;
    });

    if (!filtered.length) {
      el.detailTableBody.innerHTML =
        '<tr><td colspan="5" style="text-align:center;color:#4D5E7C;padding:20px;">No hay equipos con este filtro.</td></tr>';
      return;
    }

    el.detailTableBody.innerHTML = filtered
      .map((r) => {
        const trClass = r.checkStatus === 'missing' ? 'tr-missing' : r.checkStatus === 'other_uploader' ? 'tr-other' : '';
        const pill =
          r.checkStatus === 'missing'
            ? '<span class="pill-state pill-missing">Falta subir</span>'
            : r.checkStatus === 'other_uploader'
              ? '<span class="pill-state pill-other">Subido por otro</span>'
              : '<span class="pill-state pill-ok">OK</span>';
        const gradeCls = r.grade === 'Grade D' ? 'grade-d' : 'grade-c';

        let respHtml = `<strong>${escapeHtml(r.auditor || 'Sin auditor')}</strong>`;
        if (r.checkStatus === 'missing') {
          respHtml += '<div class="sub-line uploader-miss">Debe subir evidencia</div>';
        } else if (r.checkStatus === 'other_uploader') {
          respHtml += `<div class="sub-line uploader-warn">Subió: ${escapeHtml(r.uploaders.join(', '))}</div>`;
        }

        let evHtml = '<span class="uploader-miss">Sin foto ni video</span>';
        if (r.fileCount > 0) {
          const parts = [];
          if (r.photoCount > 0) parts.push(`${r.photoCount} ${r.photoCount === 1 ? 'foto' : 'fotos'}`);
          if (r.videoCount > 0) parts.push(`${r.videoCount} ${r.videoCount === 1 ? 'video' : 'videos'}`);
          if (r.otherCount > 0) parts.push(`${r.otherCount} archivo(s)`);
          const summary = parts.join(' · ') || `${r.fileCount} archivo(s)`;
          evHtml =
            `<details class="file-list-details">` +
              `<summary>${escapeHtml(summary)}</summary>` +
              `<ul>${r.files.map((f) => `<li>${escapeHtml(f.name)}</li>`).join('')}</ul>` +
            `</details>`;
        }

        return (
          `<tr class="${trClass}">` +
            `<td>${pill}</td>` +
            `<td>` +
              `<a class="unique-link" href="${escapeHtml(r.iinvisionUrl)}" target="_blank" rel="noopener noreferrer" title="Abrir ficha en iinvision">${escapeHtml(r.unique)}</a>` +
              (r.model ? `<div class="sub-line">${escapeHtml(r.model)}</div>` : '') +
            `</td>` +
            `<td><span class="grade-tag ${gradeCls}">${escapeHtml(r.grade)}</span></td>` +
            `<td>${respHtml}</td>` +
            `<td>${evHtml}</td>` +
          `</tr>`
        );
      })
      .join('');
  }

  function renderExtraNoticeBanner(rec) {
    const sum = rec.summary;
    const hasExtra = rec.extraInOneDrive.length > 0;
    const hasUnnamed = rec.unnamedFiles.length > 0;
    const hasSubfolders = rec.subfolders.length > 0;

    if (!hasExtra && !hasUnnamed && !hasSubfolders) {
      el.extraNoticeBanner.hidden = true;
      el.extraNoticeBanner.innerHTML = '';
      return;
    }

    const headParts = [];
    if (hasExtra) {
      const catBreakdown = (sum.extraByCategory || [])
        .map((c) => `${c.count} ${escapeHtml(c.label)}`)
        .join(', ');
      headParts.push(
        `En OneDrive hay <strong>${sum.totalOneDriveUniques}</strong> equipos distintos ` +
        `(<strong>${sum.coveredCount}</strong> Grado C/D + <strong>${sum.extraUniqueCount}</strong> fuera de alcance` +
        `${catBreakdown ? `: ${catBreakdown}` : ''}).`
      );
    }
    if (hasUnnamed) {
      headParts.push(
        `<strong>${rec.unnamedFiles.length}</strong> ${rec.unnamedFiles.length === 1 ? 'archivo' : 'archivos'} sin código Unique de 11 dígitos.`
      );
    }
    if (hasSubfolders) {
      headParts.push(
        `<strong>${rec.subfolders.length}</strong> ${rec.subfolders.length === 1 ? 'subcarpeta' : 'subcarpetas'} dentro del proyecto.`
      );
    }

    const listItems = [];
    for (const e of rec.extraInOneDrive) {
      const media = e.fileCount === 1 ? '1 archivo' : `${e.fileCount} archivos`;
      const who = e.uploaders && e.uploaders.length ? ` · Subió: ${escapeHtml(e.uploaders.join(', '))}` : '';
      listItems.push(
        `<li>` +
          `<a class="unique-link" href="${escapeHtml(e.iinvisionUrl || `${Core.IINVISION_ITEM_BASE}${e.unique}`)}" target="_blank" rel="noopener noreferrer">${escapeHtml(e.unique)}</a>` +
          `<span class="notice-extra-tag">${escapeHtml(e.categoryLabel || e.excelGrade || 'Fuera de alcance')}</span>` +
          `<span class="notice-extra-meta">${escapeHtml(media)}${who}</span>` +
        `</li>`
      );
    }
    for (const f of rec.unnamedFiles) {
      const who = f.uploader ? ` · Subió: ${escapeHtml(f.uploader)}` : '';
      listItems.push(
        `<li>` +
          `<strong>${escapeHtml(f.name)}</strong>` +
          `<span class="notice-extra-tag">Sin Unique</span>` +
          `<span class="notice-extra-meta">Nombre sin código de 11 dígitos${who}</span>` +
        `</li>`
      );
    }
    for (const sf of rec.subfolders) {
      const who = sf.uploader ? ` · ${escapeHtml(sf.uploader)}` : '';
      listItems.push(
        `<li>` +
          `<strong>${escapeHtml(sf.name)}</strong>` +
          `<span class="notice-extra-tag">Subcarpeta</span>` +
          `<span class="notice-extra-meta">Revisar contenido manualmente${who}</span>` +
        `</li>`
      );
    }

    const totalNotices = rec.extraInOneDrive.length + rec.unnamedFiles.length + rec.subfolders.length;
    el.extraNoticeBanner.innerHTML =
      `<details class="notice-extra-details">` +
        `<summary>` +
          `<span class="notice-extra-head">` +
            `<svg class="notice-extra-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">` +
              `<circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/>` +
            `</svg>` +
            `<span><strong>Aviso de carpeta:</strong> ${headParts.join(' ')}</span>` +
          `</span>` +
          `<span class="notice-extra-toggle">Ver ${totalNotices}</span>` +
        `</summary>` +
        `<div class="notice-extra-body">` +
          `<ul class="notice-extra-list">${listItems.join('')}</ul>` +
        `</div>` +
      `</details>`;
    el.extraNoticeBanner.hidden = false;
  }

  function renderExtraPanels() {
    // Unificado en la notificación superior (#extraNoticeBanner) para evitar duplicidad al final de la tabla
    el.extraPanels.innerHTML = '';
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
      showToast('Ingresa una dirección válida de OneDrive (https://...)');
      return;
    }
    state.baseUrl = v;
    await storageSet({ [STORAGE_BASE_URL]: v });
    el.configPanel.hidden = true;
    renderVerificationPanel();
    showToast('Carpeta base de OneDrive guardada');
  });
  el.btnRestoreConfig.addEventListener('click', async () => {
    state.baseUrl = Core.DEFAULT_ONEDRIVE_BASE_URL;
    el.inputBaseUrl.value = state.baseUrl;
    await storageSet({ [STORAGE_BASE_URL]: state.baseUrl });
    renderVerificationPanel();
    showToast('Enlace EPC restaurado');
  });

  // Combo box desplegable de Tipo de equipo
  el.btnTypeCombo.addEventListener('click', (e) => {
    e.stopPropagation();
    const opening = el.typeComboMenu.hidden;
    el.typeComboMenu.hidden = !opening;
    el.btnTypeCombo.setAttribute('aria-expanded', opening ? 'true' : 'false');
  });
  el.btnComboDefault.addEventListener('click', () => {
    state.selectedProductTypes = null;
    el.pivotCopyFeedback.hidden = true;
    renderPivot();
  });
  el.btnComboAll.addEventListener('click', () => {
    const pivot = getCurrentPivot();
    if (!pivot) return;
    state.selectedProductTypes = pivot.productTypes.map((p) => p.name);
    el.pivotCopyFeedback.hidden = true;
    renderPivot();
  });
  document.addEventListener('click', (e) => {
    if (!el.typeComboMenu.hidden && !el.typeComboWrap.contains(e.target)) {
      closeTypeCombo();
    }
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !el.typeComboMenu.hidden) closeTypeCombo();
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

  el.autoReviewForm.addEventListener('submit', (e) => {
    e.preventDefault();
    startAutoProjectReview(el.inputProjectNumber.value, el.inputProjectNumber);
  });

  el.quickReviewForm.addEventListener('submit', (e) => {
    e.preventDefault();
    startAutoProjectReview(el.inputProjectTop.value, el.inputProjectTop);
  });

  el.btnFocusIinvisionTab.addEventListener('click', () => {
    sendBg({ type: 'FOCUS_IINVISION_TAB' });
  });

  el.btnCancelAutoReview.addEventListener('click', async () => {
    await sendBg({ type: 'CANCEL_IINVISION_REVIEW' });
    stopIinvisionAnimation();
    showToast('Extracción cancelada');
  });

  el.btnVerifyOneDrive.addEventListener('click', () => {
    triggerOneDriveScan();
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

  el.btnPickLocalFolder.addEventListener('click', () => {
    el.configPanel.hidden = true;
    el.fileLocalFolder.click();
  });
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
    showToast(`${files.length} archivos revisados desde carpeta local`);
  });

  el.selectStatusFilter.addEventListener('change', () => {
    state.statusFilter = el.selectStatusFilter.value;
    renderDetailTable();
  });

  el.selectAuditorFilter.addEventListener('change', () => {
    state.auditorFilter = el.selectAuditorFilter.value;
    renderDetailTable();
  });

  let searchDebounceTimer = null;
  el.inputSearch.addEventListener('input', () => {
    state.searchText = el.inputSearch.value;
    clearTimeout(searchDebounceTimer);
    searchDebounceTimer = setTimeout(() => {
      renderDetailTable();
    }, 110);
  });

  // Delegación única para filas de auditores (0 fuga de listeners al refrescar)
  el.auditorCards.addEventListener('click', (e) => {
    const rec = state.reconciliation;
    if (!rec) return;
    const teamsBtn = e.target.closest('[data-teams-aud]');
    if (teamsBtn) {
      openAuditorInTeams(rec, teamsBtn.getAttribute('data-teams-aud'));
      return;
    }
    const filterNode = e.target.closest('[data-filter-aud]');
    if (filterNode) {
      const aud = filterNode.getAttribute('data-filter-aud');
      state.auditorFilter = state.auditorFilter === aud ? '' : aud;
      el.selectAuditorFilter.value = state.auditorFilter;
      renderDetailTable();
    }
  });

  el.btnCopyTeamsAll.addEventListener('click', () => {
    if (!state.reconciliation) return;
    copyText(Core.buildTeamsAlertMessage(state.reconciliation), 'Aviso copiado para Teams');
  });

  el.btnExportCsv.addEventListener('click', () => {
    if (!state.reconciliation) return;
    const csv = Core.buildReportCsv(state.reconciliation);
    const proj = (state.dataset && state.dataset.primaryProject) || 'proyecto';
    downloadBlob(new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8' }), `Verificacion_CD_${proj}.csv`);
    showToast('Archivo CSV descargado');
  });

  // ---------- Directorio de Teams y apertura con enlace oficial ----------
  function renderTeamsDirectory() {
    const entries = Object.entries(state.teamsDirectory || {})
      .filter(([, email]) => Core.isValidTeamsUser(email))
      .sort((a, b) => a[0].localeCompare(b[0], 'es'));
    if (!entries.length) {
      el.teamsDirList.innerHTML = '<span class="muted" style="font-size:12px;">Aún no hay usuarios guardados.</span>';
      return;
    }
    el.teamsDirList.innerHTML = entries
      .map(
        ([name, email]) =>
          `<div class="teams-dir-chip">` +
            `<strong>${escapeHtml(name)}</strong>` +
            `<span>${escapeHtml(email)}</span>` +
            `<button type="button" class="teams-dir-del" data-del-teams="${escapeHtml(name)}" title="Quitar a ${escapeHtml(name)}">×</button>` +
          `</div>`
      )
      .join('');
  }

  el.teamsDirList.addEventListener('click', async (e) => {
    const btn = e.target.closest('[data-del-teams]');
    if (!btn) return;
    const key = btn.getAttribute('data-del-teams');
    if (Object.prototype.hasOwnProperty.call(Core.DEFAULT_TEAMS_DIRECTORY, key)) {
      state.teamsDirectory[key] = '';
    } else {
      delete state.teamsDirectory[key];
    }
    await storageSet({ [STORAGE_TEAMS_DIR]: state.teamsDirectory });
    renderTeamsDirectory();
    if (state.reconciliation) renderAuditorCards(state.reconciliation);
    showToast(`Se quitó a ${key} del directorio`);
  });

  async function saveTeamsUser(name, email) {
    const cleanName = String(name || '').trim();
    const cleanEmail = String(email || '').trim().toLowerCase();
    if (!cleanName || !Core.isValidTeamsUser(cleanEmail)) return false;
    state.teamsDirectory[cleanName] = cleanEmail;
    await storageSet({ [STORAGE_TEAMS_DIR]: state.teamsDirectory });
    renderTeamsDirectory();
    if (state.reconciliation) renderAuditorCards(state.reconciliation);
    return true;
  }

  function launchOfficialTeamsChat(auditorName, userEmail, fullMessage, compactMessage) {
    const link = Core.buildTeamsChatDeepLink(userEmail, fullMessage, { compactMessage });
    if (!link) return false;
    window.open(link.url, '_blank', 'noopener,noreferrer');
    if (link.truncated) {
      showToast(`Abriendo Teams (${auditorName}) — lista muy larga: versión completa copiada al portapapeles`);
    } else {
      showToast(`Abriendo chat de ${auditorName} en Teams`);
    }
    return true;
  }

  function closeTeamsModal() {
    el.teamsModal.hidden = true;
    el.teamsModalError.hidden = true;
    state.pendingTeamsModal = null;
  }

  function openTeamsLinkModal(auditorName, fullMessage, compactMessage) {
    state.pendingTeamsModal = { auditorName, fullMessage, compactMessage };
    el.teamsModalTitle.textContent = `Vincular Teams — ${auditorName}`;
    el.teamsModalDesc.innerHTML =
      `Ingresa el usuario de <strong>Chat</strong> de <strong>${escapeHtml(auditorName)}</strong> (ej. <code>dariog@sa.epctech.com</code>). ` +
      `Se guardará para abrir su chat directo siempre con un clic.`;
    el.inputTeamsModalEmail.value = '';
    el.teamsModalError.hidden = true;
    el.teamsModal.hidden = false;
    setTimeout(() => el.inputTeamsModalEmail.focus(), 30);
  }

  function openAuditorInTeams(rec, auditorName) {
    const fullMessage = Core.buildTeamsAlertMessage(rec, auditorName);
    const compactMessage = Core.buildTeamsAlertMessage(rec, auditorName, { compact: true });
    // Copiar en paralelo SIN bloquear el clic del usuario (evita bloqueo de ventana emergente en Chrome)
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(fullMessage).catch(() => {});
      }
    } catch (_) {
      // continuar con la apertura inmediata de Teams
    }

    const mappedEmail = Core.lookupAuditorTeamsUser(auditorName, state.teamsDirectory);
    if (mappedEmail) {
      launchOfficialTeamsChat(auditorName, mappedEmail, fullMessage, compactMessage);
      return;
    }
    openTeamsLinkModal(auditorName, fullMessage, compactMessage);
  }

  el.btnAddTeamsUser.addEventListener('click', async () => {
    const name = el.inputTeamsAuditor.value.trim();
    const email = el.inputTeamsEmail.value.trim();
    if (!name) {
      showToast('Escribe el nombre del auditor como aparece en el Excel');
      el.inputTeamsAuditor.focus();
      return;
    }
    if (!Core.isValidTeamsUser(email)) {
      showToast('Ingresa un usuario de Chat válido (ej. dariog@sa.epctech.com)');
      el.inputTeamsEmail.focus();
      return;
    }
    await saveTeamsUser(name, email);
    el.inputTeamsAuditor.value = '';
    el.inputTeamsEmail.value = '';
    showToast(`✓ ${name} vinculado a ${email.toLowerCase()}`);
  });

  el.btnTeamsModalClose.addEventListener('click', closeTeamsModal);
  el.teamsModal.addEventListener('click', (e) => {
    if (e.target === el.teamsModal) closeTeamsModal();
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !el.teamsModal.hidden) closeTeamsModal();
  });

  el.btnTeamsModalCopyOnly.addEventListener('click', async () => {
    const pending = state.pendingTeamsModal;
    closeTeamsModal();
    if (pending) {
      await copyText(pending.fullMessage, `Aviso de ${pending.auditorName} copiado para Teams`);
    }
  });

  function submitTeamsModal() {
    const pending = state.pendingTeamsModal;
    if (!pending) return;
    const email = el.inputTeamsModalEmail.value.trim();
    if (!Core.isValidTeamsUser(email)) {
      el.teamsModalError.textContent = 'Ingresa un correo de Chat válido (ej. dariog@sa.epctech.com).';
      el.teamsModalError.hidden = false;
      el.inputTeamsModalEmail.focus();
      return;
    }
    closeTeamsModal();
    launchOfficialTeamsChat(pending.auditorName, email, pending.fullMessage, pending.compactMessage);
    saveTeamsUser(pending.auditorName, email).catch(() => {});
  }

  el.btnTeamsModalSave.addEventListener('click', submitTeamsModal);
  el.inputTeamsModalEmail.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      submitTeamsModal();
    }
  });

  function applyIncomingScan(incoming) {
    if (!incoming || !state.dataset) return false;
    const proj = state.dataset.primaryProject;
    if (!proj || incoming.projectId === proj || incoming.projectId === 'CARPETA') {
      state.scan = { ...incoming, source: 'onedrive' };
      stopScanAnimation();
      renderVerificationPanel();
      showToast('✓ OneDrive verificado');
      return true;
    }
    return false;
  }

  // ---------- Recepción directa en memoria desde iinvision (sin disco ni cuota de 10 MB) ----------
  if (typeof chrome !== 'undefined' && chrome.runtime && chrome.runtime.onMessage) {
    chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
      if (msg && msg.type === 'IINVISION_RESULT' && msg.result) {
        sendResponse({ received: true });
        applyIncomingIinvisionResult(msg.result);
        return false;
      }
      return false;
    });
  }

  // ---------- Escucha en vivo de progreso y resultado desde iinvision y OneDrive ----------
  if (typeof chrome !== 'undefined' && chrome.storage && chrome.storage.onChanged) {
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area !== 'local') return;

      if (changes[IINVISION_PROGRESS_KEY] && changes[IINVISION_PROGRESS_KEY].newValue) {
        updateIinvisionAnimation(changes[IINVISION_PROGRESS_KEY].newValue);
      }

      if (changes[IINVISION_RESULT_KEY] && changes[IINVISION_RESULT_KEY].newValue) {
        applyIncomingIinvisionResult(changes[IINVISION_RESULT_KEY].newValue);
      }

      if (changes[PROGRESS_KEY] && changes[PROGRESS_KEY].newValue) {
        updateScanAnimation(changes[PROGRESS_KEY].newValue);
      }

      if (changes[LAST_SCAN_KEY] && changes[LAST_SCAN_KEY].newValue) {
        applyIncomingScan(changes[LAST_SCAN_KEY].newValue);
      }
    });
  }

  // Respaldo al recuperar el foco del tablero: sincronizar si el resultado ya se guardó en storage
  document.addEventListener('visibilitychange', async () => {
    if (document.hidden) return;

    if (state.extractingIinvision) {
      const data = await storageGet([IINVISION_RESULT_KEY, PENDING_IINVISION_KEY]);
      const invRes = data && data[IINVISION_RESULT_KEY];
      const invPending = data && data[PENDING_IINVISION_KEY];
      if (invRes && invRes.completedAt && Date.now() - invRes.completedAt < 2 * 60 * 1000) {
        await applyIncomingIinvisionResult(invRes);
        return;
      }
      if (!invPending) {
        stopIinvisionAnimation();
      }
    }

    if (state.scanning && state.dataset) {
      const data = await storageGet([LAST_SCAN_KEY, 'autSuperPendingScan']);
      const incoming = data && data[LAST_SCAN_KEY];
      const pending = data && data.autSuperPendingScan;
      if (incoming && incoming.scannedAt && Date.now() - incoming.scannedAt < 2 * 60 * 1000) {
        if (!pending) {
          applyIncomingScan(incoming);
        }
      }
    }
  });

  // ---------- Inicialización ----------
  (async function init() {
    const saved = await storageGet([STORAGE_BASE_URL, STORAGE_TEAMS_DIR, IINVISION_RESULT_KEY]);
    if (saved && saved[STORAGE_BASE_URL]) {
      state.baseUrl = saved[STORAGE_BASE_URL];
    }
    if (saved && saved[STORAGE_TEAMS_DIR] && typeof saved[STORAGE_TEAMS_DIR] === 'object') {
      state.teamsDirectory = { ...Core.DEFAULT_TEAMS_DIRECTORY, ...saved[STORAGE_TEAMS_DIR] };
    }
    el.inputBaseUrl.value = state.baseUrl;

    // Si se abrió con #proyecto=1195581 (ej. desde la píldora en OneDrive), prellenar la caja
    try {
      const m = /proyecto=([^&]+)/i.exec(location.hash || '');
      if (m && m[1]) {
        const cleanProj = IinvisionDom
          ? IinvisionDom.normalizeProjectInput(decodeURIComponent(m[1]))
          : decodeURIComponent(m[1]);
        if (cleanProj) el.inputProjectNumber.value = cleanProj;
      }
    } catch (_) {
      // ignore
    }

    renderTeamsDirectory();
    renderAll();

    // Si quedó un resultado reciente recién capturado, aplicarlo; si no, enfocar la caja de proyecto
    const pendingRes = saved && saved[IINVISION_RESULT_KEY];
    if (pendingRes && pendingRes.completedAt && Date.now() - pendingRes.completedAt < 2 * 60 * 1000) {
      await applyIncomingIinvisionResult(pendingRes);
    } else if (!state.dataset) {
      el.inputProjectNumber.focus();
    }
  })();
})();
