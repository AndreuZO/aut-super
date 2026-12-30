// Generador 100% local y sin dependencias externas de archivos Excel (.xlsx) OOXML
// con TABLA DINÁMICA NATIVA DE MICROSOFT EXCEL (pivotTable + pivotCache + theme Office #4F81BD).
// Crea un libro con 2 pestañas:
//   - "TAB 1": Tabla dinámica real e interactiva (Campos de tabla dinámica, filtros desplegables,
//              estilo PivotStyleMedium9 con cabecera azul #4F81BD) vinculada a TAB2.
//   - "TAB2" : Contenido completo importado de iinvision (encabezado congelado + autofiltro).
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.AutSuperXlsxWriter = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const GRADE_ORDER = ['Grade A', 'Grade B', 'Grade C', 'Grade D', 'Grade E'];

  const HEADER_ALIASES = {
    unique: ['unique #', 'unico', 'unique', 'unique id', 'id unico'],
    project: ['project #', 'proyecto', 'project', 'project id', 'nro proyecto'],
    productType: ['product type', 'tipo de producto', 'tipo producto'],
    condition: ['condition', 'condicion', 'grade', 'grado'],
    auditedCondition: ['audited condition', 'estado auditado', 'condicion auditada'],
    auditor: ['auditor', 'audited by', 'auditado por'],
  };

  // Tabla CRC-32 estándar IEEE 802.3 para archivos ZIP válidos en Microsoft Excel
  const CRC_TABLE = (() => {
    const tbl = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      tbl[n] = c >>> 0;
    }
    return tbl;
  })();

  /**
   * Calcula CRC-32 IEEE 802.3 de un Uint8Array.
   * @param {Uint8Array} bytes
   * @returns {number}
   */
  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  /**
   * Comprime bytes con DEFLATE raw (método 8 de ZIP) en navegador o Node.js.
   * @param {Uint8Array} raw
   * @returns {Promise<{ method: number, data: Uint8Array }>}
   */
  async function deflateRaw(raw) {
    if (typeof CompressionStream === 'function') {
      try {
        const cs = new CompressionStream('deflate-raw');
        const writer = cs.writable.getWriter();
        writer.write(raw);
        writer.close();
        const chunks = [];
        const reader = cs.readable.getReader();
        let total = 0;
        for (;;) {
          const { value, done } = await reader.read();
          if (done) break;
          chunks.push(value);
          total += value.byteLength;
        }
        const out = new Uint8Array(total);
        let off = 0;
        for (const c of chunks) {
          out.set(c, off);
          off += c.byteLength;
        }
        return { method: 8, data: out };
      } catch (_) {
        // Fallback a método 0
      }
    }
    if (typeof require === 'function') {
      const zlib = require('zlib');
      const buf = zlib.deflateRawSync(Buffer.from(raw.buffer, raw.byteOffset, raw.byteLength));
      return { method: 8, data: new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength) };
    }
    return { method: 0, data: raw };
  }

  const UTF8_ENCODER = new TextEncoder();
  const RE_NEEDS_XML_ESC = /[&<>"'\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/;

  /**
   * Empaqueta archivos de texto UTF-8 en un contenedor ZIP válido con CRC-32 (compresión en paralelo).
   * @param {Array<{ name: string, content: string }>} files
   * @returns {Promise<Uint8Array>}
   */
  async function buildZip(files) {
    const encoded = await Promise.all(
      files.map(async (f) => {
        const nameBytes = UTF8_ENCODER.encode(f.name);
        const rawBytes = UTF8_ENCODER.encode(f.content);
        const crc = crc32(rawBytes);
        const { method, data: compBytes } = await deflateRaw(rawBytes);
        return { nameBytes, rawBytes, crc, method, compBytes };
      })
    );

    const localChunks = [];
    const centralChunks = [];
    let offset = 0;

    const dosTime = 0;
    const dosDate = ((2026 - 1980) << 9) | (1 << 5) | 1;

    for (const item of encoded) {
      const { nameBytes, rawBytes, crc, method, compBytes } = item;

      const lfh = new Uint8Array(30);
      const lv = new DataView(lfh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0, true);
      lv.setUint16(8, method, true);
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, compBytes.byteLength, true);
      lv.setUint32(22, rawBytes.byteLength, true);
      lv.setUint16(26, nameBytes.byteLength, true);
      lv.setUint16(28, 0, true);
      localChunks.push(lfh, nameBytes, compBytes);

      const cdh = new Uint8Array(46);
      const cv = new DataView(cdh.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0, true);
      cv.setUint16(10, method, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, compBytes.byteLength, true);
      cv.setUint32(24, rawBytes.byteLength, true);
      cv.setUint16(28, nameBytes.byteLength, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      centralChunks.push(cdh, nameBytes);

      offset += lfh.byteLength + nameBytes.byteLength + compBytes.byteLength;
    }

    let cdSize = 0;
    for (const c of centralChunks) cdSize += c.byteLength;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, cdSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const out = new Uint8Array(offset + cdSize + eocd.byteLength);
    let pos = 0;
    for (const c of localChunks) { out.set(c, pos); pos += c.byteLength; }
    for (const c of centralChunks) { out.set(c, pos); pos += c.byteLength; }
    out.set(eocd, pos);
    return out;
  }

  /**
   * Convierte índice de columna base 0 a letra Excel (0 -> "A", 26 -> "AA").
   * @param {number} idx
   * @returns {string}
   */
  function indexToColRef(idx) {
    let n = idx + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  /**
   * Escapa texto para XML 1.0 eliminando caracteres de control inválidos (ruta rápida sin regex en textos limpios).
   * @param {string} val
   * @returns {string}
   */
  function escXml(val) {
    const s = String(val == null ? '' : val);
    if (!RE_NEEDS_XML_ESC.test(s)) return s;
    return s
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function normHeader(s) {
    return String(s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim();
  }

  function isPureInt(s) {
    return /^\d{1,15}$/.test(s) && (s.length === 1 || !s.startsWith('0'));
  }

  function isPureDecimal(s) {
    return /^-?\d+\.\d+$/.test(s) && s.length <= 15 && Number.isFinite(Number(s));
  }

  function isPureNumber(s) {
    return isPureInt(s) || isPureDecimal(s);
  }

  /**
   * Normaliza los encabezados de la fila 1 garantizando que todos sean no vacíos y únicos
   * (requisito estricto de Microsoft Excel para cualquier PivotCache).
   * @param {string[][]} rawRows
   * @returns {{ headers: string[], dataRows: string[][], maxCols: number }}
   */
  function sanitizeTable(rawRows) {
    if (!Array.isArray(rawRows) || rawRows.length < 2) {
      return { headers: ['Único'], dataRows: [['0']], maxCols: 1 };
    }
    const rawHeader = rawRows[0] || [];
    let maxCols = rawHeader.length;
    for (let r = 1; r < rawRows.length; r++) {
      if (Array.isArray(rawRows[r]) && rawRows[r].length > maxCols) {
        maxCols = rawRows[r].length;
      }
    }
    // Recortar columnas finales vacías sin encabezado (sin copiar el arreglo)
    while (maxCols > 1) {
      const col = maxCols - 1;
      const h = String(rawHeader[col] == null ? '' : rawHeader[col]).trim();
      if (h) break;
      let anyVal = false;
      for (let r = 1; r < rawRows.length; r++) {
        const row = rawRows[r];
        if (row && row[col] != null && String(row[col]).trim() !== '') {
          anyVal = true;
          break;
        }
      }
      if (!anyVal) maxCols--;
      else break;
    }

    const usedLower = new Set();
    const headers = [];
    for (let c = 0; c < maxCols; c++) {
      let base = String(rawHeader[c] == null ? '' : rawHeader[c]).trim() || `Columna ${c + 1}`;
      let candidate = base;
      let suffix = 2;
      while (usedLower.has(candidate.toLowerCase())) {
        candidate = `${base} (${suffix++})`;
      }
      usedLower.add(candidate.toLowerCase());
      headers.push(candidate);
    }

    const dataRows = [];
    for (let r = 1; r < rawRows.length; r++) {
      const src = rawRows[r] || [];
      const row = new Array(maxCols);
      let hasAny = false;
      for (let c = 0; c < maxCols; c++) {
        const v = c < src.length && src[c] != null ? String(src[c]).trim() : '';
        row[c] = v;
        if (v !== '') hasAny = true;
      }
      if (hasAny) dataRows.push(row);
    }

    return { headers, dataRows, maxCols };
  }

  function findHeaderIndex(headers, aliasList) {
    const norms = headers.map(normHeader);
    for (const a of aliasList) {
      const idx = norms.indexOf(a);
      if (idx !== -1) return idx;
    }
    return -1;
  }

  function compareSharedValues(a, b, isGradeCol) {
    if (a.type === 'm' && b.type === 'm') return 0;
    if (a.type === 'm') return 1;
    if (b.type === 'm') return -1;
    const sa = String(a.v);
    const sb = String(b.v);
    if (isGradeCol) {
      const ia = GRADE_ORDER.indexOf(sa);
      const ib = GRADE_ORDER.indexOf(sb);
      if (ia !== -1 && ib !== -1) return ia - ib;
      if (ia !== -1) return -1;
      if (ib !== -1) return 1;
    }
    if (a.type === 'n' && b.type === 'n') return Number(a.v) - Number(b.v);
    return sa.localeCompare(sb, 'es');
  }

  /**
   * Tabla de cadenas compartidas (xl/sharedStrings.xml).
   */
  function createSharedStrings() {
    const map = new Map();
    const list = [];
    return {
      add(str) {
        const s = String(str == null ? '' : str);
        if (map.has(s)) return map.get(s);
        const idx = list.length;
        map.set(s, idx);
        list.push(s);
        return idx;
      },
      toXml() {
        const items = list
          .map((s) => {
            const cleaned = escXml(s);
            const preserve = /^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : '';
            return `<si><t${preserve}>${cleaned}</t></si>`;
          })
          .join('');
        return (
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${list.length}" uniqueCount="${list.length}">${items}</sst>`
        );
      },
    };
  }

  /**
   * Tema Office 2007-2010 exacto (accent1 = #4F81BD) para que PivotStyleMedium9
   * muestre exactamente el color azul corporativo de la cabecera en Microsoft Excel.
   * @returns {string}
   */
  function buildThemeXml() {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme 2007 - 2010">' +
        '<a:themeElements>' +
          '<a:clrScheme name="Office 2007 - 2010">' +
            '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
            '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
            '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>' +
            '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>' +
            '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>' +
            '<a:accent2><a:srgbClr val="C0504D"/></a:accent2>' +
            '<a:accent3><a:srgbClr val="9BBB59"/></a:accent3>' +
            '<a:accent4><a:srgbClr val="8064A2"/></a:accent4>' +
            '<a:accent5><a:srgbClr val="4BACC6"/></a:accent5>' +
            '<a:accent6><a:srgbClr val="F79646"/></a:accent6>' +
            '<a:hlink><a:srgbClr val="0000FF"/></a:hlink>' +
            '<a:folHlink><a:srgbClr val="800080"/></a:folHlink>' +
          '</a:clrScheme>' +
          '<a:fontScheme name="Office 2007 - 2010">' +
            '<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>' +
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>' +
          '</a:fontScheme>' +
          '<a:fmtScheme name="Office 2007 - 2010">' +
            '<a:fillStyleLst>' +
              '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
              '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="50000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="35000"><a:schemeClr val="phClr"><a:tint val="37000"/><a:satMod val="300000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="15000"/><a:satMod val="350000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill>' +
              '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:shade val="51000"/><a:satMod val="130000"/></a:schemeClr></a:gs><a:gs pos="80000"><a:schemeClr val="phClr"><a:shade val="93000"/><a:satMod val="130000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="94000"/><a:satMod val="135000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="0"/></a:gradFill>' +
            '</a:fillStyleLst>' +
            '<a:lnStyleLst>' +
              '<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/><a:satMod val="105000"/></a:schemeClr></a:solidFill><a:prstDash val="solid"/></a:ln>' +
              '<a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
              '<a:ln w="38100" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
            '</a:lnStyleLst>' +
            '<a:effectStyleLst>' +
              '<a:effectStyle><a:effectLst/></a:effectStyle>' +
              '<a:effectStyle><a:effectLst/></a:effectStyle>' +
              '<a:effectStyle><a:effectLst/></a:effectStyle>' +
            '</a:effectStyleLst>' +
            '<a:bgFillStyleLst>' +
              '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
              '<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill>' +
              '<a:solidFill><a:schemeClr val="phClr"><a:shade val="95000"/></a:schemeClr></a:solidFill>' +
            '</a:bgFillStyleLst>' +
          '</a:fmtScheme>' +
        '</a:themeElements>' +
        '<a:objectDefaults/>' +
        '<a:extraClrSchemeLst/>' +
      '</a:theme>'
    );
  }

  /**
   * Genera xl/styles.xml compatible con PivotTable nativo (PivotStyleMedium9 + pivotButton="1")
   * y cabecera gris oscura (#7A7A7A) de TAB2.
   * Índices cellXfs:
   *  0 = Normal (Calibri 11)
   *  1 = Encabezado TAB2 (fondo #7A7A7A, texto blanco — igual a iinvision)
   *  2 = Número entero ("0", evita notación científica en Unique de 11 dígitos)
   *  3 = Valor de datos PivotTable (numFmtId=0)
   *  4 = Botón PivotTable (pivotButton="1", usado en A1 y A3)
   *  5 = Etiqueta fila nivel 0 / Total general (alineado a la izquierda)
   *  6 = Etiqueta fila nivel 1 (indent="1" para Grade B/C/D)
   *  7 = Etiqueta fila nivel 2 (indent="2" para Auditor)
   */
  function buildStylesXml() {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2">' +
          '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' +
          '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' +
        '</fonts>' +
        '<fills count="3">' +
          '<fill><patternFill patternType="none"/></fill>' +
          '<fill><patternFill patternType="gray125"/></fill>' +
          '<fill><patternFill patternType="solid"><fgColor rgb="FF4F81BD"/></patternFill></fill>' +
        '</fills>' +
        '<borders count="1">' +
          '<border><left/><right/><top/><bottom/><diagonal/></border>' +
        '</borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="8">' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
          '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
          '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" pivotButton="1"/>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left"/></xf>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" indent="1"/></xf>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" indent="2"/></xf>' +
        '</cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '<dxfs count="0"/>' +
        '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleMedium9"/>' +
      '</styleSheet>'
    );
  }

  /**
   * Analiza los campos de TAB2 y construye:
   * - xl/pivotCache/pivotCacheDefinition1.xml
   * - xl/pivotCache/pivotCacheRecords1.xml
   * - xl/pivotTables/pivotTable1.xml
   * - xl/worksheets/sheet1.xml (TAB 1 con celdas pre-calculadas consistentes con el PivotTable)
   */
  function buildPivotArtifacts({ headers, dataRows, maxCols, allowedProductTypes, showAuditors, sst }) {
    const uniqueCol = Math.max(0, findHeaderIndex(headers, HEADER_ALIASES.unique));
    const projectCol = findHeaderIndex(headers, HEADER_ALIASES.project);
    const productTypeCol = findHeaderIndex(headers, HEADER_ALIASES.productType);
    let conditionCol = findHeaderIndex(headers, HEADER_ALIASES.condition);
    if (conditionCol === -1) conditionCol = findHeaderIndex(headers, HEADER_ALIASES.auditedCondition);
    const auditorCol = findHeaderIndex(headers, HEADER_ALIASES.auditor);

    // Campos que van en los ejes del PivotTable (requieren <sharedItems count="N"> y referencias <x v="..."/>)
    // Incluimos siempre Auditor como 3er nivel de fila para que en Excel aparezca el botón [+] / [-]
    // en cada grado y se puedan desplegar los auditores sin tocar nada.
    const rowFieldCols = [];
    if (projectCol >= 0) rowFieldCols.push(projectCol);
    if (conditionCol >= 0 && !rowFieldCols.includes(conditionCol)) rowFieldCols.push(conditionCol);
    const hasAuditorRowField = auditorCol >= 0 && !rowFieldCols.includes(auditorCol);
    if (hasAuditorRowField) rowFieldCols.push(auditorCol);
    if (!rowFieldCols.length) rowFieldCols.push(uniqueCol);

    const collapseAuditors = hasAuditorRowField && !showAuditors && rowFieldCols.length >= 2;
    const parentOfAuditorCol = collapseAuditors ? rowFieldCols[rowFieldCols.length - 2] : -1;
    const maxVisibleDepth = collapseAuditors ? rowFieldCols.length - 2 : rowFieldCols.length - 1;

    const hasPageField = productTypeCol >= 0 && !rowFieldCols.includes(productTypeCol);
    const axisColSet = new Set(rowFieldCols);
    if (hasPageField) axisColSet.add(productTypeCol);

    // 1. Construir sharedItems por cada columna
    const sharedByCol = new Map(); // colIdx -> { list: [{type, v, key}], map: Map<key, idx>, meta }
    const cacheFieldsXml = [];

    for (let c = 0; c < maxCols; c++) {
      const isAxis = axisColSet.has(c);
      let hasStr = false;
      let hasNum = false;
      let hasInt = true;
      let hasBlank = false;
      let minVal = Infinity;
      let maxVal = -Infinity;
      const distinct = new Map();

      for (const row of dataRows) {
        const raw = row[c] || '';
        if (raw === '') {
          hasBlank = true;
          if (isAxis && !distinct.has('__BLANK__')) distinct.set('__BLANK__', { type: 'm', v: '', key: '__BLANK__' });
        } else if (isPureNumber(raw)) {
          const num = Number(raw);
          hasNum = true;
          if (!isPureInt(raw)) hasInt = false;
          if (num < minVal) minVal = num;
          if (num > maxVal) maxVal = num;
          const k = `n:${raw}`;
          if (isAxis && !distinct.has(k)) distinct.set(k, { type: 'n', v: raw, key: k });
        } else {
          hasStr = true;
          const k = `s:${raw}`;
          if (isAxis && !distinct.has(k)) distinct.set(k, { type: 's', v: raw, key: k });
        }
      }

      const attrs = [];
      if (hasNum && !hasStr) {
        if (!hasBlank) attrs.push('containsSemiMixedTypes="0"');
        attrs.push('containsString="0"');
        if (hasBlank) attrs.push('containsBlank="1"');
        attrs.push('containsNumber="1"');
        if (hasInt) attrs.push('containsInteger="1"');
        attrs.push(`minValue="${minVal}"`, `maxValue="${maxVal}"`);
      } else if (hasStr && hasNum) {
        attrs.push('containsMixedTypes="1"');
        if (hasBlank) attrs.push('containsBlank="1"');
        attrs.push('containsNumber="1"');
        if (hasInt) attrs.push('containsInteger="1"');
        attrs.push(`minValue="${minVal}"`, `maxValue="${maxVal}"`);
      } else if (hasBlank && !hasStr && !hasNum) {
        attrs.push('containsNonDate="0"', 'containsString="0"', 'containsBlank="1"');
      } else if (hasBlank) {
        attrs.push('containsBlank="1"');
      }

      if (isAxis) {
        const list = [...distinct.values()].sort((a, b) => compareSharedValues(a, b, c === conditionCol));
        const idxMap = new Map();
        const itemsXml = list
          .map((item, idx) => {
            idxMap.set(item.key, idx);
            if (item.type === 'm') return '<m/>';
            if (item.type === 'n') return `<n v="${escXml(item.v)}"/>`;
            return `<s v="${escXml(item.v)}"/>`;
          })
          .join('');
        sharedByCol.set(c, { list, idxMap });
        attrs.push(`count="${list.length}"`);
        cacheFieldsXml.push(
          `<cacheField name="${escXml(headers[c])}" numFmtId="0"><sharedItems ${attrs.join(' ')}>${itemsXml}</sharedItems></cacheField>`
        );
      } else {
        const attrStr = attrs.length ? ' ' + attrs.join(' ') : '';
        cacheFieldsXml.push(
          `<cacheField name="${escXml(headers[c])}" numFmtId="0"><sharedItems${attrStr}/></cacheField>`
        );
      }
    }

    // 2. Construir pivotCacheRecords1.xml (1 registro <r> por cada fila de datos en TAB2)
    const sharedArr = new Array(maxCols);
    for (let c = 0; c < maxCols; c++) sharedArr[c] = sharedByCol.get(c) || null;
    const recordsXml = dataRows
      .map((row) => {
        const parts = new Array(maxCols);
        for (let c = 0; c < maxCols; c++) {
          const raw = row[c] || '';
          const shared = sharedArr[c];
          if (shared) {
            const key = raw === '' ? '__BLANK__' : isPureNumber(raw) ? `n:${raw}` : `s:${raw}`;
            parts[c] = `<x v="${shared.idxMap.get(key)}"/>`;
          } else if (raw === '') {
            parts[c] = '<m/>';
          } else if (isPureNumber(raw)) {
            parts[c] = `<n v="${escXml(raw)}"/>`;
          } else {
            parts[c] = `<s v="${escXml(raw)}"/>`;
          }
        }
        return `<r>${parts.join('')}</r>`;
      })
      .join('');

    const lastCol = indexToColRef(maxCols - 1);
    const totalTab2Rows = dataRows.length + 1;

    const pivotCacheDefXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      `r:id="rId1" refreshOnLoad="1" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="${dataRows.length}">` +
        `<cacheSource type="worksheet"><worksheetSource ref="A1:${lastCol}${totalTab2Rows}" sheet="TAB2"/></cacheSource>` +
        `<cacheFields count="${maxCols}">${cacheFieldsXml.join('')}</cacheFields>` +
      '</pivotCacheDefinition>';

    const pivotCacheRecordsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      `count="${dataRows.length}">${recordsXml}</pivotCacheRecords>`;

    // 3. Evaluar filtro activo de Tipo de producto (qué índices quedan visibles u ocultos con h="1")
    const allowedSet = Array.isArray(allowedProductTypes) && allowedProductTypes.length > 0
      ? new Set(allowedProductTypes)
      : null;

    const hiddenPageIndices = new Set();
    const visiblePageIndices = [];
    let filterDisplayLabel = '(Todas)';

    if (hasPageField) {
      const ptShared = sharedByCol.get(productTypeCol).list;
      for (let i = 0; i < ptShared.length; i++) {
        const label = ptShared[i].type === 'm' ? '(Sin tipo)' : String(ptShared[i].v);
        if (allowedSet && !allowedSet.has(label)) {
          hiddenPageIndices.add(i);
        } else {
          visiblePageIndices.push(i);
        }
      }
      if (hiddenPageIndices.size === 0) {
        filterDisplayLabel = '(Todas)';
      } else if (visiblePageIndices.length === 1) {
        const only = ptShared[visiblePageIndices[0]];
        filterDisplayLabel = only.type === 'm' ? '(en blanco)' : String(only.v);
      } else {
        filterDisplayLabel = '(Varios elementos)';
      }
    }

    // 4. Filtrar filas de datos activas y calcular árbol exacto de rowItems + celdas de TAB 1
    const activeRows = hasPageField && hiddenPageIndices.size > 0
      ? dataRows.filter((row) => {
          const raw = row[productTypeCol] || '';
          const key = raw === '' ? '__BLANK__' : isPureNumber(raw) ? `n:${raw}` : `s:${raw}`;
          const idx = sharedByCol.get(productTypeCol).idxMap.get(key);
          return !hiddenPageIndices.has(idx);
        })
      : dataRows;

    // Agrupar recursivamente según rowFieldCols (ej. [Proyecto, Condición] o [Proyecto, Condición, Auditor])
    function buildTree(rows, depth) {
      const col = rowFieldCols[depth];
      const shared = sharedByCol.get(col);
      const groups = new Map(); // sharedIdx -> row[]
      for (const row of rows) {
        const raw = row[col] || '';
        const key = raw === '' ? '__BLANK__' : isPureNumber(raw) ? `n:${raw}` : `s:${raw}`;
        const idx = shared.idxMap.get(key);
        if (!groups.has(idx)) groups.set(idx, []);
        groups.get(idx).push(row);
      }
      return [...groups.entries()]
        .sort((a, b) => a[0] - b[0])
        .map(([idx, subRows]) => {
          const item = shared.list[idx];
          return {
            depth,
            idx,
            item,
            count: subRows.length,
            children: depth + 1 < rowFieldCols.length ? buildTree(subRows, depth + 1) : [],
          };
        });
    }

    const tree = buildTree(activeRows, 0);

    // Aplanar árbol en rowItems XML + filas de celdas para TAB 1 (sheet1.xml)
    const rowItemsXml = [];
    const tab1DataRows = [];
    const startHeaderRow = hasPageField ? 3 : 1;
    let curRow = startHeaderRow + 1;

    function flattenTree(nodes) {
      for (const node of nodes) {
        const rAttr = node.depth > 0 ? ` r="${node.depth}"` : '';
        const xEl = node.idx === 0 ? '<x/>' : `<x v="${node.idx}"/>`;
        rowItemsXml.push(`<i${rAttr}>${xEl}</i>`);

        const labelStyle = node.depth === 0 ? 5 : node.depth === 1 ? 6 : 7;
        const rowNum = curRow++;
        let cellA;
        if (node.item.type === 'n') {
          cellA = `<c r="A${rowNum}" s="${labelStyle}"><v>${escXml(node.item.v)}</v></c>`;
        } else {
          const txt = node.item.type === 'm' ? '(en blanco)' : String(node.item.v);
          cellA = `<c r="A${rowNum}" s="${labelStyle}" t="s"><v>${sst.add(txt)}</v></c>`;
        }
        const cellB = `<c r="B${rowNum}" s="3"><v>${node.count}</v></c>`;
        tab1DataRows.push(`<row r="${rowNum}">${cellA}${cellB}</row>`);

        if (node.depth < maxVisibleDepth && node.children.length) flattenTree(node.children);
      }
    }

    flattenTree(tree);

    // Fila Total general
    const totalRow = curRow;
    rowItemsXml.push('<i t="grand"><x/></i>');
    tab1DataRows.push(
      `<row r="${totalRow}">` +
        `<c r="A${totalRow}" s="5" t="s"><v>${sst.add('Total general')}</v></c>` +
        `<c r="B${totalRow}" s="3"><v>${activeRows.length}</v></c>` +
      '</row>'
    );

    // 5. Construir xl/pivotTables/pivotTable1.xml
    const pivotFieldsXml = [];
    for (let c = 0; c < maxCols; c++) {
      if (c === uniqueCol && !axisColSet.has(c)) {
        pivotFieldsXml.push('<pivotField dataField="1" showAll="0"/>');
      } else if (hasPageField && c === productTypeCol) {
        const list = sharedByCol.get(c).list;
        const itemsXml = list
          .map((_, idx) => (hiddenPageIndices.has(idx) ? `<item h="1" x="${idx}"/>` : `<item x="${idx}"/>`))
          .join('');
        pivotFieldsXml.push(
          `<pivotField axis="axisPage" multipleItemSelectionAllowed="1" showAll="0"><items count="${list.length + 1}">${itemsXml}<item t="default"/></items></pivotField>`
        );
      } else if (rowFieldCols.includes(c)) {
        const list = sharedByCol.get(c).list;
        const sdAttr = collapseAuditors && c === parentOfAuditorCol ? ' sd="0"' : '';
        const itemsXml = list.map((_, idx) => `<item${sdAttr} x="${idx}"/>`).join('');
        const extraData = c === uniqueCol ? ' dataField="1"' : '';
        pivotFieldsXml.push(
          `<pivotField axis="axisRow"${extraData} showAll="0"><items count="${list.length + 1}">${itemsXml}<item t="default"/></items></pivotField>`
        );
      } else {
        pivotFieldsXml.push('<pivotField showAll="0"/>');
      }
    }

    const rowFieldsXml = rowFieldCols.map((c) => `<field x="${c}"/>`).join('');
    const pageFieldsXml = hasPageField
      ? `<pageFields count="1"><pageField fld="${productTypeCol}" hier="-1"/></pageFields>`
      : '';

    const baseFieldIdx = rowFieldCols[0] !== uniqueCol ? rowFieldCols[0] : (maxCols > 1 ? (uniqueCol === 0 ? 1 : 0) : 0);
    const dataFieldName = `Cuenta de ${headers[uniqueCol]}`;
    const pivotTableXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" ' +
      'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" ' +
      'name="TablaDinamica1" cacheId="1" applyNumberFormats="0" applyBorderFormats="0" ' +
      'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" ' +
      'dataCaption="Valores" updatedVersion="8" minRefreshableVersion="3" useAutoFormatting="1" ' +
      'itemPrintTitles="1" createdVersion="8" indent="0" outline="1" outlineData="1" multipleFieldFilters="0">' +
        `<location ref="A${startHeaderRow}:B${totalRow}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"${hasPageField ? ' rowPageCount="1" colPageCount="1"' : ''}/>` +
        `<pivotFields count="${maxCols}">${pivotFieldsXml.join('')}</pivotFields>` +
        `<rowFields count="${rowFieldCols.length}">${rowFieldsXml}</rowFields>` +
        `<rowItems count="${rowItemsXml.length}">${rowItemsXml.join('')}</rowItems>` +
        '<colItems count="1"><i/></colItems>' +
        pageFieldsXml +
        `<dataFields count="1"><dataField name="${escXml(dataFieldName)}" fld="${uniqueCol}" subtotal="count" baseField="${baseFieldIdx}" baseItem="0"/></dataFields>` +
        '<pivotTableStyleInfo name="PivotStyleMedium9" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
        '<extLst>' +
          '<ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
            '<x14:pivotTableDefinition hideValuesRow="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/>' +
          '</ext>' +
          '<ext uri="{747A6164-185A-40DC-8AA5-F01512510D54}" xmlns:xpdl="http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout">' +
            '<xpdl:pivotTableDefinition16/>' +
          '</ext>' +
        '</extLst>' +
      '</pivotTableDefinition>';

    // 6. Construir xl/worksheets/sheet1.xml (TAB 1)
    const tab1HeaderRows = [];
    if (hasPageField) {
      tab1HeaderRows.push(
        `<row r="1">` +
          `<c r="A1" s="4" t="s"><v>${sst.add(headers[productTypeCol])}</v></c>` +
          `<c r="B1" t="s"><v>${sst.add(filterDisplayLabel)}</v></c>` +
        '</row>'
      );
    }
    tab1HeaderRows.push(
      `<row r="${startHeaderRow}">` +
        `<c r="A${startHeaderRow}" s="4" t="s"><v>${sst.add('Etiquetas de fila')}</v></c>` +
        `<c r="B${startHeaderRow}" t="s"><v>${sst.add(dataFieldName)}</v></c>` +
      '</row>'
    );

    const activeRow = Math.min(totalRow, startHeaderRow + 1);
    const colAWidth = hasAuditorRowField ? 34 : 20;
    const tab1Xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        `<dimension ref="A1:B${totalRow}"/>` +
        `<sheetViews><sheetView tabSelected="1" workbookViewId="0"><selection activeCell="A${activeRow}" sqref="A${activeRow}"/></sheetView></sheetViews>` +
        '<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/>' +
        `<cols><col min="1" max="1" width="${colAWidth}" bestFit="1" customWidth="1"/><col min="2" max="2" width="21" bestFit="1" customWidth="1"/></cols>` +
        `<sheetData>${tab1HeaderRows.join('')}${tab1DataRows.join('')}</sheetData>` +
      '</worksheet>';

    return {
      tab1Xml,
      pivotTableXml,
      pivotCacheDefXml,
      pivotCacheRecordsXml,
    };
  }

  /**
   * Construye el XML de la hoja "TAB2" con el contenido completo importado de iinvision.
   * Fila 1 congelada con fondo gris oscuro (#7A7A7A) y autofiltro activo.
   */
  function buildTab2Xml(headers, dataRows, maxCols, sst) {
    const colWidths = new Array(maxCols).fill(12);
    const sampleLimit = Math.min(dataRows.length, 40);
    for (let c = 0; c < maxCols; c++) {
      let w = Math.min(34, Math.max(12, headers[c].length + 4));
      for (let r = 0; r < sampleLimit; r++) {
        const len = (dataRows[r][c] || '').length;
        const t = Math.min(34, Math.max(12, len + 3));
        if (t > w) w = t;
      }
      colWidths[c] = w;
    }
    if (colWidths[0] < 16) colWidths[0] = 16;
    if (colWidths.length > 1 && colWidths[1] < 14) colWidths[1] = 14;

    const colsXml = colWidths
      .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
      .join('');

    const colRefs = new Array(maxCols);
    for (let c = 0; c < maxCols; c++) colRefs[c] = indexToColRef(c);

    const rowsXml = new Array(dataRows.length + 1);
    // Fila 1: encabezados (estilo 1: azul corporativo #4F81BD + texto blanco)
    const headCells = headers
      .map((h, cIdx) => `<c r="${colRefs[cIdx]}1" s="1" t="s"><v>${sst.add(h)}</v></c>`)
      .join('');
    rowsXml[0] = `<row r="1" ht="20" customHeight="1">${headCells}</row>`;

    for (let rIdx = 0; rIdx < dataRows.length; rIdx++) {
      const row = dataRows[rIdx];
      const rowNum = rIdx + 2;
      const cells = [];
      for (let cIdx = 0; cIdx < maxCols; cIdx++) {
        const raw = row[cIdx];
        if (raw === '') continue;
        const ref = `${colRefs[cIdx]}${rowNum}`;
        if (isPureInt(raw)) {
          cells.push(`<c r="${ref}" s="2"><v>${raw}</v></c>`);
        } else if (isPureDecimal(raw)) {
          cells.push(`<c r="${ref}" s="0"><v>${raw}</v></c>`);
        } else {
          cells.push(`<c r="${ref}" s="0" t="s"><v>${sst.add(raw)}</v></c>`);
        }
      }
      rowsXml[rIdx + 1] = `<row r="${rowNum}">${cells.join('')}</row>`;
    }

    const lastCol = colRefs[maxCols - 1];
    const dimRef = `A1:${lastCol}${dataRows.length + 1}`;

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `<dimension ref="${dimRef}"/>` +
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>' +
        '<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/>' +
        `<cols>${colsXml}</cols>` +
        `<sheetData>${rowsXml.join('')}</sheetData>` +
        `<autoFilter ref="${dimRef}"/>` +
      '</worksheet>'
    );
  }

  /**
   * Genera el archivo Excel (.xlsx) completo con Tabla Dinámica nativa de Microsoft Excel:
   *  - Pestaña 1 ("TAB 1"): PivotTable real vinculada a TAB2, con estilo azul #4F81BD (PivotStyleMedium9)
   *                         y filtro de Tipo de producto activo (excluyendo BOS/accesorios por defecto).
   *  - Pestaña 2 ("TAB2") : Datos completos originales importados de iinvision.
   * @param {{ rawRows: string[][], allowedProductTypes?: string[]|null, showAuditors?: boolean }} params
   * @returns {Promise<Uint8Array>}
   */
  async function createProjectWorkbook(params) {
    const { headers, dataRows, maxCols } = sanitizeTable(params.rawRows);
    const sst = createSharedStrings();

    const { tab1Xml, pivotTableXml, pivotCacheDefXml, pivotCacheRecordsXml } = buildPivotArtifacts({
      headers,
      dataRows,
      maxCols,
      allowedProductTypes: params.allowedProductTypes || null,
      showAuditors: Boolean(params.showAuditors),
      sst,
    });
    const tab2Xml = buildTab2Xml(headers, dataRows, maxCols, sst);

    const contentTypesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
        '<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>' +
        '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
        '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
      '</Types>';

    const rootRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const workbookXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<workbookPr defaultThemeVersion="124226"/>' +
        '<sheets>' +
          '<sheet name="TAB 1" sheetId="1" r:id="rId1"/>' +
          '<sheet name="TAB2" sheetId="2" r:id="rId2"/>' +
        '</sheets>' +
        '<pivotCaches>' +
          '<pivotCache cacheId="1" r:id="rId3"/>' +
        '</pivotCaches>' +
      '</workbook>';

    const workbookRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>' +
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
      '</Relationships>';

    const sheet1RelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>' +
      '</Relationships>';

    const pivotTableRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>' +
      '</Relationships>';

    const pivotCacheRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/>' +
      '</Relationships>';

    return buildZip([
      { name: '[Content_Types].xml', content: contentTypesXml },
      { name: '_rels/.rels', content: rootRelsXml },
      { name: 'xl/workbook.xml', content: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', content: workbookRelsXml },
      { name: 'xl/theme/theme1.xml', content: buildThemeXml() },
      { name: 'xl/styles.xml', content: buildStylesXml() },
      { name: 'xl/sharedStrings.xml', content: sst.toXml() },
      { name: 'xl/worksheets/sheet1.xml', content: tab1Xml },
      { name: 'xl/worksheets/_rels/sheet1.xml.rels', content: sheet1RelsXml },
      { name: 'xl/worksheets/sheet2.xml', content: tab2Xml },
      { name: 'xl/pivotTables/pivotTable1.xml', content: pivotTableXml },
      { name: 'xl/pivotTables/_rels/pivotTable1.xml.rels', content: pivotTableRelsXml },
      { name: 'xl/pivotCache/pivotCacheDefinition1.xml', content: pivotCacheDefXml },
      { name: 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', content: pivotCacheRelsXml },
      { name: 'xl/pivotCache/pivotCacheRecords1.xml', content: pivotCacheRecordsXml },
    ]);
  }

  return {
    createProjectWorkbook,
    indexToColRef,
    crc32,
  };
});
