// Núcleo funcional puro de Aut Super: normalización ES/EN de equipos iinvision,
// generación de tabla dinámica, cruce de evidencias Grado C/D contra OneDrive y exportación.
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.AutSuperCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const DEFAULT_ONEDRIVE_BASE_URL =
    'https://epctech-my.sharepoint.com/shared?id=%2Fpersonal%2Fkatherinei%5Fsa%5Fepctech%5Fcom%2FDocuments%2FREPORTES%20EPC%20PERU%2F3%2E%20ENVIO%20DE%20REPORTE%20AUDITORIA%20Y%20COBRO%20ALMACENAJE%2FFOTOS%20DE%20AUDITORIA&listurl=%2Fpersonal%2Fkatherinei%5Fsa%5Fepctech%5Fcom%2FDocuments&sortField=Modified&isAscending=false&viewid=357d7163%2D1387%2D4baf%2Da25b%2De31bad33e4ac';

  const IINVISION_ITEM_BASE = 'https://iinvision.epcglobalsolutions.com/Item/Detail/';

  const REQUIRED_GRADES = new Set(['Grade C', 'Grade D']);
  const GRADE_ORDER = ['Grade A', 'Grade B', 'Grade C', 'Grade D', 'Grade E'];

  const PHOTO_EXTS = new Set(['jpg', 'jpeg', 'png', 'webp', 'heic', 'heif', 'bmp', 'gif', 'tif', 'tiff', 'avif']);
  const VIDEO_EXTS = new Set(['mp4', 'mov', 'avi', 'mkv', 'webm', '3gp', 'm4v', 'wmv', 'mpeg', 'mpg']);

  const COLUMN_ALIASES = {
    unique: ['unique #', 'unico', 'unique', 'unique id', 'id unico'],
    project: ['project #', 'proyecto', 'project', 'project id', 'nro proyecto'],
    serial: ['serial #', 'numero de serie', 'serial', 'serial number'],
    status: ['status', 'estado'],
    productType: ['product type', 'tipo de producto', 'tipo producto'],
    manufacturer: ['manufacturer', 'fabricante', 'marca'],
    model: ['model', 'modelo'],
    modelFull: ['model (full)', 'modelo (completo)'],
    condition: ['condition', 'condicion', 'grade', 'grado'],
    auditedCondition: ['audited condition', 'estado auditado', 'condicion auditada'],
    auditor: ['auditor', 'audited by', 'auditado por'],
    dateAudited: ['date audited', 'fecha de la auditoria', 'fecha auditoria'],
    damages: ['damage(s)', 'dano(s)', 'damages', 'danos'],
    notes: ['notes', 'notas'],
    client: ['client', 'cliente'],
    locationName: ['location name', 'ubicacion nombre', 'nombre ubicacion'],
    location: ['location', 'ubicacion'],
    disposition: ['disposition', 'disposicion'],
    auditType: ['audit type', 'tipo de auditoria'],
  };

  /**
   * Normaliza una cadena removiendo tildes, convirtiendo a minúsculas y colapsando espacios.
   * @param {string} str
   * @returns {string}
   */
  function normalizeText(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim();
  }

  /**
   * Normaliza un código Unique (conserva solo dígitos; si viene con notación decimal ".0", la limpia).
   * @param {string|number} value
   * @returns {string}
   */
  function normalizeUnique(value) {
    const raw = String(value == null ? '' : value).trim().replace(/\.0+$/, '');
    const digits = raw.replace(/\D/g, '');
    return digits || raw;
  }

  /**
   * Normaliza el valor de grado a formato estándar "Grade A" .. "Grade E".
   * @param {string} raw
   * @returns {string}
   */
  function normalizeGrade(raw) {
    const s = String(raw || '').trim();
    if (!s) return '';
    const m = /^(?:grade|grado)\s*([a-z0-9+-]+)$/i.exec(s) || /^([a-f])$/i.exec(s);
    if (m) return `Grade ${m[1].toUpperCase()}`;
    return s;
  }

  /**
   * Localiza índices de columna por alias bilingües ES/EN.
   * @param {string[]} headerRow
   * @returns {Record<string, number>}
   */
  function mapColumns(headerRow) {
    const normHeaders = (headerRow || []).map(normalizeText);
    const map = {};
    for (const [key, aliases] of Object.entries(COLUMN_ALIASES)) {
      let idx = -1;
      for (const alias of aliases) {
        idx = normHeaders.indexOf(alias);
        if (idx !== -1) break;
      }
      map[key] = idx;
    }
    return map;
  }

  /**
   * Convierte la matriz de filas de un Excel de iinvision en objetos normalizados de equipo.
   * @param {string[][]} rows
   * @returns {{ items: object[], projectIds: string[], primaryProject: string, client: string, locationName: string, language: string, warnings: string[] }}
   */
  function normalizeIinvisionRows(rows) {
    if (!Array.isArray(rows) || rows.length < 2) {
      throw new Error('El archivo no contiene suficientes filas (se requiere encabezado y al menos un equipo).');
    }
    const headers = rows[0];
    const col = mapColumns(headers);
    if (col.unique === -1) {
      throw new Error('No se encontró la columna "Único" o "Unique #" en el archivo importado.');
    }

    const normHeaders = headers.map(normalizeText);
    const language = normHeaders.includes('unico') || normHeaders.includes('proyecto') ? 'es' : 'en';
    const warnings = [];
    if (col.condition === -1 && col.auditedCondition === -1) {
      warnings.push('No se encontró la columna de Condición/Grado en el archivo.');
    }
    if (col.auditor === -1) {
      warnings.push('No se encontró la columna Auditor en el archivo.');
    }

    const get = (r, key) => {
      const idx = col[key];
      return idx >= 0 && idx < r.length ? String(r[idx] == null ? '' : r[idx]).trim() : '';
    };

    const items = [];
    const seenUniques = new Set();
    const projectCounts = new Map();
    let client = '';
    let locationName = '';

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!Array.isArray(r)) continue;
      const unique = normalizeUnique(get(r, 'unique'));
      if (!unique || !/^\d{6,}$/.test(unique)) continue;

      if (seenUniques.has(unique)) {
        warnings.push(`Unique duplicado en el Excel: ${unique} (se conserva la primera aparición).`);
        continue;
      }
      seenUniques.add(unique);

      const projectRaw = normalizeUnique(get(r, 'project'));
      const project = projectRaw || (unique.length >= 11 ? unique.slice(0, 7) : '');
      const status = get(r, 'status');
      const productType = get(r, 'productType') || '(Sin tipo)';
      const condition = normalizeGrade(get(r, 'condition'));
      const auditedCondition = normalizeGrade(get(r, 'auditedCondition'));
      const grade = condition || auditedCondition;
      const auditor = get(r, 'auditor');
      const dateAudited = get(r, 'dateAudited');

      const statusNorm = normalizeText(status);
      const isAudited = Boolean(grade) || (Boolean(auditor) && statusNorm !== 'received' && statusNorm !== 'recibido');
      const requiresEvidence = isAudited && REQUIRED_GRADES.has(grade);

      const itemClient = get(r, 'client');
      const itemLocName = get(r, 'locationName');
      if (!client && itemClient) client = itemClient;
      if (!locationName && itemLocName) locationName = itemLocName;
      if (project) projectCounts.set(project, (projectCounts.get(project) || 0) + 1);

      items.push({
        unique,
        project,
        serial: get(r, 'serial'),
        status,
        productType,
        manufacturer: get(r, 'manufacturer'),
        model: get(r, 'model') || get(r, 'modelFull'),
        grade,
        condition,
        auditedCondition,
        auditor,
        dateAudited,
        damages: get(r, 'damages'),
        notes: get(r, 'notes'),
        location: get(r, 'location'),
        disposition: get(r, 'disposition'),
        client: itemClient,
        locationName: itemLocName,
        isAudited,
        requiresEvidence,
        iinvisionUrl: `${IINVISION_ITEM_BASE}${unique}`,
      });
    }

    const projectIds = [...projectCounts.keys()].sort((a, b) => projectCounts.get(b) - projectCounts.get(a));
    const primaryProject = projectIds[0] || '';

    return {
      items,
      projectIds,
      primaryProject,
      client,
      locationName,
      language,
      warnings,
    };
  }

  /**
   * Ordena etiquetas de grado: Grade A..E primero, luego alfabético y "(Sin grado)" al final.
   * @param {string} a
   * @param {string} b
   * @returns {number}
   */
  function compareGrades(a, b) {
    if (a === b) return 0;
    if (a === '(Sin grado)') return 1;
    if (b === '(Sin grado)') return -1;
    const ia = GRADE_ORDER.indexOf(a);
    const ib = GRADE_ORDER.indexOf(b);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return a.localeCompare(b, 'es');
  }

  /**
   * Construye la tabla dinámica equivalente a Hoja1 de Excel:
   * Filtro: Product Type / Tipo de producto
   * Filas: Proyecto -> Condición (Grado) -> Auditor
   * Valores: Cuenta de Único
   * @param {object[]} items
   * @param {{ productTypes?: string[]|null }} [options]
   */
  function buildPivotTable(items, options) {
    const opts = options || {};
    const typeCounts = new Map();
    for (const it of items) {
      const pt = it.productType || '(Sin tipo)';
      typeCounts.set(pt, (typeCounts.get(pt) || 0) + 1);
    }
    const productTypes = [...typeCounts.entries()]
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name, 'es'));

    const allowed = Array.isArray(opts.productTypes) && opts.productTypes.length > 0
      ? new Set(opts.productTypes)
      : null;

    const filtered = allowed ? items.filter((it) => allowed.has(it.productType || '(Sin tipo)')) : items;
    const byProject = new Map();

    for (const it of filtered) {
      const proj = it.project || '(Sin proyecto)';
      const grade = it.grade || '(Sin grado)';
      const auditor = it.auditor || '(Sin auditor)';

      if (!byProject.has(proj)) byProject.set(proj, new Map());
      const byGrade = byProject.get(proj);
      if (!byGrade.has(grade)) byGrade.set(grade, new Map());
      const byAuditor = byGrade.get(grade);
      byAuditor.set(auditor, (byAuditor.get(auditor) || 0) + 1);
    }

    const projects = [...byProject.keys()].sort().map((project) => {
      const byGrade = byProject.get(project);
      let projectTotal = 0;
      const grades = [...byGrade.keys()].sort(compareGrades).map((grade) => {
        const byAuditor = byGrade.get(grade);
        let gradeTotal = 0;
        const auditors = [...byAuditor.entries()]
          .sort((a, b) => a[0].localeCompare(b[0], 'es'))
          .map(([auditor, total]) => {
            gradeTotal += total;
            return { auditor, total };
          });
        projectTotal += gradeTotal;
        return { grade, total: gradeTotal, auditors };
      });
      return { project, total: projectTotal, grades };
    });

    return {
      productTypes,
      selectedProductTypes: allowed ? [...allowed] : null,
      projects,
      grandTotal: filtered.length,
    };
  }

  /**
   * Construye la URL directa a la carpeta de un proyecto dentro del compartido de OneDrive.
   * @param {string} baseUrl URL del compartido raíz (FOTOS DE AUDITORIA).
   * @param {string} projectId Número de proyecto (ej. "1200733").
   * @returns {string}
   */
  function buildProjectFolderUrl(baseUrl, projectId) {
    const cleanBase = String(baseUrl || DEFAULT_ONEDRIVE_BASE_URL).trim();
    const proj = String(projectId || '').trim();
    if (!proj) return cleanBase;
    try {
      const u = new URL(cleanBase);
      const id = u.searchParams.get('id');
      if (id) {
        const basePath = id.replace(/\/+$/, '');
        // Evitar duplicar si el enlace base ya terminaba en el mismo proyecto
        const lastSeg = basePath.split('/').pop();
        const nextId = lastSeg === proj ? basePath : `${basePath}/${proj}`;
        u.searchParams.set('id', nextId);
        return u.toString();
      }
    } catch (_) {
      // Fallback simple si no es URL válida
    }
    return cleanBase;
  }

  /**
   * Extrae el número de proyecto desde una URL de carpeta compartida de SharePoint/OneDrive.
   * @param {string} urlStr
   * @returns {string|null}
   */
  function extractProjectIdFromUrl(urlStr) {
    try {
      const u = new URL(urlStr);
      const id = u.searchParams.get('id') || '';
      const segments = id.split('/').filter(Boolean);
      const last = segments[segments.length - 1] || '';
      if (/^\d{5,9}$/.test(last)) return last;
    } catch (_) {
      return null;
    }
    return null;
  }

  /**
   * Clasifica el tipo de medio según extensión del archivo o bandera de carpeta.
   * @param {string} filename
   * @param {boolean} [isFolder]
   * @returns {'folder'|'photo'|'video'|'other'}
   */
  function classifyMediaType(filename, isFolder) {
    if (isFolder) return 'folder';
    const clean = String(filename || '').trim();
    const dot = clean.lastIndexOf('.');
    if (dot === -1) return 'other';
    const ext = clean.slice(dot + 1).toLowerCase();
    if (PHOTO_EXTS.has(ext)) return 'photo';
    if (VIDEO_EXTS.has(ext)) return 'video';
    return 'other';
  }

  /**
   * Extrae el Unique de 11 dígitos presente en el nombre de un archivo de OneDrive.
   * Si aparecen varios bloques de 11 dígitos, prioriza el que comienza con projectId.
   * @param {string} filename
   * @param {string} [projectId]
   * @returns {string|null}
   */
  function extractUniqueFromFilename(filename, projectId) {
    const s = String(filename || '');
    const matches = s.match(/(?<!\d)\d{11}(?!\d)/g);
    if (!matches || !matches.length) return null;
    if (projectId) {
      const pref = matches.find((m) => m.startsWith(String(projectId)));
      if (pref) return pref;
    }
    return matches[0];
  }

  /**
   * Tokeniza un nombre completo para comparación tolerante (ignora tildes, mayúsculas y segundos nombres).
   * @param {string} name
   * @returns {string[]}
   */
  function tokenizePersonName(name) {
    return normalizeText(name)
      .replace(/[^a-z0-9\s]/g, ' ')
      .split(/\s+/)
      .filter((t) => t.length >= 2);
  }

  /**
   * Compara el nombre del Auditor en iinvision contra "Modificado por" en OneDrive.
   * Tolera segundos nombres (ej. "Andreu Zapata Oscco" vs "Andreu Jesus Zapata Oscco")
   * y truncamientos leves al final del último apellido.
   * @param {string} auditorName
   * @param {string} uploaderName
   * @returns {boolean}
   */
  function namesMatch(auditorName, uploaderName) {
    const a = tokenizePersonName(auditorName);
    const b = tokenizePersonName(uploaderName);
    if (!a.length || !b.length) return false;
    if (a.join(' ') === b.join(' ')) return true;

    const shorter = a.length <= b.length ? a : b;
    const longer = a.length <= b.length ? b : a;
    const longerSet = new Set(longer);

    // Todos los tokens del nombre más corto aparecen en el más largo (ej. omisión de segundo nombre)
    if (shorter.length >= 2 && shorter.every((tok) => longerSet.has(tok))) {
      return true;
    }

    // Coincidencia de los primeros >=2 tokens + prefijo del siguiente (por si OneDrive truncó el último apellido)
    let matched = 0;
    const unmatchedShort = [];
    for (const tok of shorter) {
      if (longerSet.has(tok)) matched++;
      else unmatchedShort.push(tok);
    }
    if (matched >= 2) {
      if (unmatchedShort.length === 0) return true;
      if (unmatchedShort.length === 1) {
        const rem = unmatchedShort[0];
        if (longer.some((lt) => lt.startsWith(rem) || rem.startsWith(lt))) return true;
      }
    }

    // Fallback: primer nombre + primer apellido iguales
    if (a.length >= 2 && b.length >= 2 && a[0] === b[0]) {
      const aRest = a.slice(1);
      const bRest = b.slice(1);
      if (aRest.some((t) => bRest.includes(t))) return true;
    }

    return false;
  }

  /**
   * Realiza el cruce completo entre los equipos del Excel de iinvision y los archivos leídos en OneDrive.
   * Agrupa múltiples fotos/videos del mismo Unique como una sola evidencia cubierta.
   * @param {object[]} items Equipos normalizados desde iinvision.
   * @param {Array<{ name: string, uploader?: string, isFolder?: boolean, modifiedText?: string }>} onedriveEntries
   * @param {{ projectId?: string }} [options]
   */
  function reconcileEvidence(items, onedriveEntries, options) {
    const projectId = (options && options.projectId) || (items[0] && items[0].project) || '';
    const itemByUnique = new Map();
    for (const it of items) itemByUnique.set(it.unique, it);

    const requiredItems = items.filter((it) => it.requiresEvidence);
    const unauditedItems = items.filter((it) => !it.isAudited);

    // Agrupar entradas de OneDrive por Unique (múltiples fotos/videos cuentan como 1 Unique)
    const filesByUnique = new Map();
    const subfolders = [];
    const unnamedFiles = [];

    for (const raw of onedriveEntries || []) {
      const name = String(raw && raw.name ? raw.name : '').trim();
      if (!name) continue;
      const isFolder = Boolean(raw.isFolder);
      const mediaType = classifyMediaType(name, isFolder);
      const uploader = String(raw.uploader || '').trim();
      const unique = extractUniqueFromFilename(name, projectId);

      if (isFolder) {
        subfolders.push({ name, uploader, unique, modifiedText: raw.modifiedText || '' });
        // Si alguien nombró una subcarpeta con un Unique, también la registramos como aviso separado
        continue;
      }

      if (!unique) {
        unnamedFiles.push({ name, uploader, mediaType, reason: 'Nombre sin Unique de 11 dígitos' });
        continue;
      }

      if (!filesByUnique.has(unique)) {
        filesByUnique.set(unique, {
          unique,
          files: [],
          photoCount: 0,
          videoCount: 0,
          otherCount: 0,
          uploaders: [],
        });
      }
      const bucket = filesByUnique.get(unique);
      bucket.files.push({ name, uploader, mediaType, modifiedText: raw.modifiedText || '' });
      if (mediaType === 'photo') bucket.photoCount++;
      else if (mediaType === 'video') bucket.videoCount++;
      else bucket.otherCount++;
      if (uploader && !bucket.uploaders.includes(uploader)) {
        bucket.uploaders.push(uploader);
      }
    }

    const rows = [];
    const missing = [];
    const otherUploader = [];
    const ok = [];
    const requiredSet = new Set();

    for (const it of requiredItems) {
      requiredSet.add(it.unique);
      const ev = filesByUnique.get(it.unique);
      if (!ev) {
        const rec = {
          ...it,
          checkStatus: 'missing',
          fileCount: 0,
          photoCount: 0,
          videoCount: 0,
          otherCount: 0,
          uploaders: [],
          files: [],
          alertMessage: it.auditor
            ? `Falta evidencia en OneDrive — responsable: ${it.auditor}`
            : 'Falta evidencia en OneDrive (sin auditor asignado)',
        };
        rows.push(rec);
        missing.push(rec);
        continue;
      }

      const hasUploaderInfo = ev.uploaders.length > 0;
      const matchesAuditor = !it.auditor || !hasUploaderInfo || ev.uploaders.some((u) => namesMatch(it.auditor, u));
      const checkStatus = matchesAuditor ? 'ok' : 'other_uploader';
      const rec = {
        ...it,
        checkStatus,
        fileCount: ev.files.length,
        photoCount: ev.photoCount,
        videoCount: ev.videoCount,
        otherCount: ev.otherCount,
        uploaders: ev.uploaders,
        files: ev.files,
        alertMessage: checkStatus === 'other_uploader'
          ? `Subido por ${ev.uploaders.join(', ')} (auditó ${it.auditor})`
          : '',
      };
      rows.push(rec);
      if (checkStatus === 'ok') ok.push(rec);
      else otherUploader.push(rec);
    }

    // Ordenar filas: primero faltantes, luego subido por otro usuario, luego OK; dentro por Unique
    const statusRank = { missing: 0, other_uploader: 1, ok: 2 };
    rows.sort((a, b) => statusRank[a.checkStatus] - statusRank[b.checkStatus] || a.unique.localeCompare(b.unique));

    // Archivos en OneDrive que no pertenecen a los Grado C/D requeridos
    const extraInOneDrive = [];
    for (const [unique, bucket] of filesByUnique.entries()) {
      if (requiredSet.has(unique)) continue;
      const matchedItem = itemByUnique.get(unique);
      let reason = 'No figura en el Excel de este proyecto';
      if (matchedItem) {
        reason = matchedItem.grade
          ? `En el Excel figura como ${matchedItem.grade} (no requiere evidencia C/D)`
          : 'En el Excel figura sin grado / sin auditar';
      }
      extraInOneDrive.push({
        unique,
        fileCount: bucket.files.length,
        photoCount: bucket.photoCount,
        videoCount: bucket.videoCount,
        uploaders: bucket.uploaders,
        files: bucket.files,
        excelGrade: matchedItem ? matchedItem.grade : '',
        excelAuditor: matchedItem ? matchedItem.auditor : '',
        reason,
      });
    }
    extraInOneDrive.sort((a, b) => a.unique.localeCompare(b.unique));

    // Resumen agrupado por Auditor responsable
    const auditorMap = new Map();
    for (const r of rows) {
      const key = r.auditor || '(Sin auditor)';
      if (!auditorMap.has(key)) {
        auditorMap.set(key, {
          auditor: key,
          totalRequired: 0,
          ok: 0,
          otherUploader: 0,
          missing: 0,
          missingUniques: [],
        });
      }
      const stat = auditorMap.get(key);
      stat.totalRequired++;
      if (r.checkStatus === 'ok') stat.ok++;
      else if (r.checkStatus === 'other_uploader') stat.otherUploader++;
      else {
        stat.missing++;
        stat.missingUniques.push(r.unique);
      }
    }

    const byAuditor = [...auditorMap.values()]
      .map((s) => ({
        ...s,
        covered: s.ok + s.otherUploader,
        completionPct: s.totalRequired ? Math.round(((s.ok + s.otherUploader) / s.totalRequired) * 100) : 100,
      }))
      .sort((a, b) => b.missing - a.missing || a.auditor.localeCompare(b.auditor, 'es'));

    const gradeCCount = requiredItems.filter((i) => i.grade === 'Grade C').length;
    const gradeDCount = requiredItems.filter((i) => i.grade === 'Grade D').length;
    const coveredCount = ok.length + otherUploader.length;

    return {
      projectId,
      summary: {
        totalExcelItems: items.length,
        totalRequired: requiredItems.length,
        gradeCCount,
        gradeDCount,
        coveredCount,
        okCount: ok.length,
        otherUploaderCount: otherUploader.length,
        missingCount: missing.length,
        extraUniqueCount: extraInOneDrive.length,
        unnamedFileCount: unnamedFiles.length,
        subfolderCount: subfolders.length,
        unauditedCount: unauditedItems.length,
        totalOneDriveFiles: (onedriveEntries || []).filter((e) => !e.isFolder).length,
        completionPct: requiredItems.length ? Math.round((coveredCount / requiredItems.length) * 100) : 100,
      },
      rows,
      missing,
      otherUploader,
      ok,
      byAuditor,
      extraInOneDrive,
      unnamedFiles,
      subfolders,
      unauditedItems,
    };
  }

  /**
   * Genera un texto limpio listo para pegar en Microsoft Teams notificando faltantes.
   * @param {object} reconciliation Resultado de reconcileEvidence()
   * @param {string} [auditorFilter] Si se indica, filtra solo para ese auditor.
   * @returns {string}
   */
  function buildTeamsAlertMessage(reconciliation, auditorFilter) {
    const proj = reconciliation.projectId || 'SIN-PROYECTO';
    const list = auditorFilter
      ? reconciliation.missing.filter((r) => (r.auditor || '(Sin auditor)') === auditorFilter)
      : reconciliation.missing;

    if (!list.length) {
      return `Proyecto ${proj}: verificación completa — todos los equipos Grado C/D tienen evidencia en OneDrive.`;
    }

    const lines = [`⚠️ Proyecto ${proj} — Faltan evidencias Grado C/D en OneDrive (${list.length}):`];
    const groups = new Map();
    for (const r of list) {
      const aud = r.auditor || '(Sin auditor)';
      if (!groups.has(aud)) groups.set(aud, []);
      groups.get(aud).push(r);
    }

    for (const [aud, items] of groups.entries()) {
      lines.push('');
      lines.push(`• ${aud} (${items.length}):`);
      for (const it of items) {
        const extra = [it.grade, it.model].filter(Boolean).join(' · ');
        lines.push(`  - ${it.unique} (${extra})`);
      }
    }
    return lines.join('\n');
  }

  /**
   * Exporta el resultado de verificación a CSV UTF-8 compatible con Excel.
   * @param {object} reconciliation
   * @returns {string}
   */
  function buildReportCsv(reconciliation) {
    const q = (v) => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
    const statusLabel = {
      ok: 'OK',
      other_uploader: 'OK (Subido por otro usuario)',
      missing: 'FALTA EVIDENCIA',
    };
    const header = [
      'Proyecto',
      'Unique',
      'Grado',
      'Tipo de producto',
      'Modelo',
      'Serie',
      'Auditor responsable',
      'Estado evidencia',
      'Cantidad archivos',
      'Fotos',
      'Videos',
      'Subido por (OneDrive)',
      'Archivos en OneDrive',
      'Daños',
    ];
    const lines = [header.map(q).join(',')];
    for (const r of reconciliation.rows) {
      lines.push([
        r.project,
        r.unique,
        r.grade,
        r.productType,
        r.model,
        r.serial,
        r.auditor,
        statusLabel[r.checkStatus] || r.checkStatus,
        r.fileCount,
        r.photoCount,
        r.videoCount,
        r.uploaders.join(' / '),
        r.files.map((f) => f.name).join(' | '),
        r.damages,
      ].map(q).join(','));
    }
    return lines.join('\r\n');
  }

  return {
    DEFAULT_ONEDRIVE_BASE_URL,
    IINVISION_ITEM_BASE,
    REQUIRED_GRADES,
    normalizeText,
    normalizeUnique,
    normalizeGrade,
    normalizeIinvisionRows,
    buildPivotTable,
    buildProjectFolderUrl,
    extractProjectIdFromUrl,
    classifyMediaType,
    extractUniqueFromFilename,
    namesMatch,
    reconcileEvidence,
    buildTeamsAlertMessage,
    buildReportCsv,
  };
});
