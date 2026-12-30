// Generador 100% local y sin dependencias externas de archivos Excel (.xlsx) OOXML válidos.
// Crea un libro con 2 pestañas:
//   - "TAB 1": Tabla dinámica estilizada (idéntica al formato Excel para correo)
//   - "TAB2" : Contenido completo de los datos importados de iinvision (encabezado congelado + autofiltro)
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.AutSuperXlsxWriter = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  // Tabla CRC-32 estándar IEEE 802.3 para encabezados ZIP válidos en Microsoft Excel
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
   * Calcula CRC-32 de un Uint8Array.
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
   * Comprime bytes con DEFLATE raw (método 8 de ZIP) en Chrome o Node.js.
   * Si el entorno no soporta CompressionStream, usa método 0 (sin compresión, igualmente válido).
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
        // Fallback a método 0 (stored)
      }
    }
    if (typeof require === 'function') {
      const zlib = require('zlib');
      const buf = zlib.deflateRawSync(Buffer.from(raw.buffer, raw.byteOffset, raw.byteLength));
      return { method: 8, data: new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength) };
    }
    return { method: 0, data: raw };
  }

  /**
   * Empaqueta archivos de texto UTF-8 en un archivo ZIP válido con CRC-32 y fecha DOS.
   * @param {Array<{ name: string, content: string }>} files
   * @returns {Promise<Uint8Array>}
   */
  async function buildZip(files) {
    const encoder = new TextEncoder();
    const localChunks = [];
    const centralChunks = [];
    let offset = 0;

    // Fecha/hora DOS fija válida (2026-01-01 00:00:00)
    const dosTime = 0;
    const dosDate = ((2026 - 1980) << 9) | (1 << 5) | 1;

    for (const f of files) {
      const nameBytes = encoder.encode(f.name);
      const rawBytes = encoder.encode(f.content);
      const crc = crc32(rawBytes);
      const { method, data: compBytes } = await deflateRaw(rawBytes);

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

    const totalLen = offset + cdSize + eocd.byteLength;
    const out = new Uint8Array(totalLen);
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
   * Escapa texto para XML 1.0 eliminando caracteres de control inválidos.
   * @param {string} val
   * @returns {string}
   */
  function escXml(val) {
    return String(val == null ? '' : val)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  /**
   * Tabla de cadenas compartidas (xl/sharedStrings.xml) para compatibilidad universal con Excel.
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
   * Genera xl/styles.xml respetando estrictamente el orden de nodos exigido por Excel Desktop.
   * Índices de estilo (cellXfs):
   *  0 = Normal (Calibri 11)
   *  1 = Encabezado Tabla Dinámica izquierda (#4F81BD, blanco negrita, borde #365F91)
   *  2 = Encabezado Tabla Dinámica derecha (#4F81BD, blanco negrita, borde #365F91)
   *  3 = Fila Proyecto izquierda (#DCE6F1, negro negrita)
   *  4 = Fila Proyecto derecha numérico entero (#DCE6F1, negro negrita)
   *  5 = Fila Grado indentada (indent 2, negro normal)
   *  6 = Fila Auditor indentada (indent 4, gris oscuro)
   *  7 = Valor numérico entero derecha (numFmtId 1 -> "0")
   *  8 = Total general izquierda (negrita, borde sup #4F81BD, inf medio #365F91)
   *  9 = Total general derecha numérico (negrita, borde sup #4F81BD, inf medio #365F91)
   * 10 = Encabezado TAB2 (fondo gris oscuro #7F7F7F, blanco negrita — igual a iinvision)
   * 11 = Etiqueta filtro Fila 1 (negrita suave)
   */
  function buildStylesXml() {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="4">' +
        '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
        '<font><sz val="10.5"/><color rgb="FF334155"/><name val="Calibri"/></font>' +
      '</fonts>' +
      // Excel exige que fillId=0 sea none y fillId=1 sea gray125
      '<fills count="5">' +
        '<fill><patternFill patternType="none"/></fill>' +
        '<fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FF4F81BD"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F1"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FF7F7F7F"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="3">' +
        '<border><left/><right/><top/><bottom/><diagonal/></border>' +
        '<border><left/><right/><top style="thin"><color rgb="FF365F91"/></top><bottom style="thin"><color rgb="FF365F91"/></bottom><diagonal/></border>' +
        '<border><left/><right/><top style="thin"><color rgb="FF4F81BD"/></top><bottom style="medium"><color rgb="FF365F91"/></bottom><diagonal/></border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="12">' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
        '<xf numFmtId="1" fontId="2" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="2"/></xf>' +
        '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="4"/></xf>' +
        '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="2" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
        '<xf numFmtId="1" fontId="2" fillId="0" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="1" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>'
    );
  }

  /**
   * Construye el XML de la hoja "TAB 1" (resumen / tabla dinámica estilizada igual a la captura de Excel).
   * @param {object} pivot Resultado de Core.buildPivotTable()
   * @param {{ showAuditors?: boolean, filterLabel?: string }} opts
   * @param {object} sst Shared strings builder
   * @returns {string}
   */
  function buildTab1Xml(pivot, opts, sst) {
    const showAuditors = Boolean(opts && opts.showAuditors);
    const filterLabel = (opts && opts.filterLabel) || '(Equipos válidos)';
    const rowsXml = [];

    const cellStr = (ref, str, style) => `<c r="${ref}" s="${style}" t="s"><v>${sst.add(str)}</v></c>`;
    const cellNum = (ref, num, style, formula) =>
      `<c r="${ref}" s="${style}">${formula ? `<f>${escXml(formula)}</f>` : ''}<v>${Number(num) || 0}</v></c>`;

    // Fila 1: Filtro informativo igual que Excel (Tipo de producto | ...)
    rowsXml.push(
      `<row r="1" ht="18" customHeight="1">${cellStr('A1', 'Tipo de producto', 11)}${cellStr('B1', filterLabel, 0)}</row>`
    );

    // Fila 3: Encabezado azul Excel
    rowsXml.push(
      `<row r="3" ht="20" customHeight="1">${cellStr('A3', 'Etiquetas de fila', 1)}${cellStr('B3', 'Cuenta de Único', 2)}</row>`
    );

    let r = 4;
    const projectSumRefs = [];

    for (const proj of pivot.projects) {
      const projRow = r++;
      const gradeRows = [];
      const pendingSubRows = [];

      for (const gr of proj.grades) {
        const gradeRow = r++;
        gradeRows.push(gradeRow);
        const audRows = [];
        const pendingAud = [];

        if (showAuditors) {
          for (const aud of gr.auditors) {
            const audRow = r++;
            audRows.push(audRow);
            pendingAud.push(
              `<row r="${audRow}" ht="17" customHeight="1">${cellStr(`A${audRow}`, aud.auditor, 6)}${cellNum(`B${audRow}`, aud.total, 7)}</row>`
            );
          }
        }

        const gradeFormula = audRows.length ? `SUM(B${audRows[0]}:B${audRows[audRows.length - 1]})` : null;
        pendingSubRows.push(
          `<row r="${gradeRow}" ht="18" customHeight="1">${cellStr(`A${gradeRow}`, gr.grade, 5)}${cellNum(`B${gradeRow}`, gr.total, 7, gradeFormula)}</row>`,
          ...pendingAud
        );
      }

      const projFormula = gradeRows.length ? gradeRows.map((grRow) => `B${grRow}`).join('+') : null;
      projectSumRefs.push(`B${projRow}`);

      // Si el proyecto es puramente numérico, lo mostramos igual que Excel (alineado a la izquierda en A4)
      rowsXml.push(
        `<row r="${projRow}" ht="19" customHeight="1">${cellStr(`A${projRow}`, String(proj.project), 3)}${cellNum(`B${projRow}`, proj.total, 4, projFormula)}</row>`,
        ...pendingSubRows
      );
    }

    const totalRow = r;
    const totalFormula = projectSumRefs.length ? projectSumRefs.join('+') : null;
    rowsXml.push(
      `<row r="${totalRow}" ht="20" customHeight="1">${cellStr(`A${totalRow}`, 'Total general', 8)}${cellNum(`B${totalRow}`, pivot.grandTotal, 9, totalFormula)}</row>`
    );

    const colAWidth = showAuditors ? 34 : 22;
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<dimension ref="A1:B${totalRow}"/>` +
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><selection activeCell="A3" sqref="A3"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="16"/>' +
      `<cols><col min="1" max="1" width="${colAWidth}" customWidth="1"/><col min="2" max="2" width="20" customWidth="1"/></cols>` +
      `<sheetData>${rowsXml.join('')}</sheetData>` +
      '</worksheet>'
    );
  }

  /**
   * Construye el XML de la hoja "TAB2" con el contenido completo importado de iinvision.
   * Incluye fila 1 congelada con fondo gris oscuro (#7F7F7F) y autofiltro activo.
   * @param {string[][]} rawRows
   * @param {object} sst
   * @returns {string}
   */
  function buildTab2Xml(rawRows, sst) {
    const safeRows = Array.isArray(rawRows) && rawRows.length > 0 ? rawRows : [['Sin datos']];
    let maxCols = 1;
    for (const row of safeRows) {
      if (Array.isArray(row) && row.length > maxCols) maxCols = row.length;
    }

    // Calcular anchos de columna cómodos a partir de encabezados y primeras filas
    const colWidths = new Array(maxCols).fill(12);
    const sampleLimit = Math.min(safeRows.length, 40);
    for (let r = 0; r < sampleLimit; r++) {
      const row = safeRows[r] || [];
      for (let c = 0; c < maxCols; c++) {
        const len = String(row[c] == null ? '' : row[c]).length;
        const target = Math.min(34, Math.max(12, len + 3));
        if (target > colWidths[c]) colWidths[c] = target;
      }
    }
    // Asegurar ancho suficiente en col A (Único) y B (Proyecto) para que nunca salgan "###"
    if (colWidths[0] < 16) colWidths[0] = 16;
    if (colWidths.length > 1 && colWidths[1] < 14) colWidths[1] = 14;

    const colsXml = colWidths
      .map((w, idx) => `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`)
      .join('');

    const rowsXml = [];
    for (let rIdx = 0; rIdx < safeRows.length; rIdx++) {
      const row = safeRows[rIdx] || [];
      const rowNum = rIdx + 1;
      const isHeader = rIdx === 0;
      const cells = [];

      for (let cIdx = 0; cIdx < maxCols; cIdx++) {
        const raw = cIdx < row.length && row[cIdx] != null ? String(row[cIdx]) : '';
        if (!isHeader && raw === '') continue;
        const ref = `${indexToColRef(cIdx)}${rowNum}`;

        if (isHeader) {
          cells.push(`<c r="${ref}" s="10" t="s"><v>${sst.add(raw)}</v></c>`);
        } else if (/^\d{1,15}$/.test(raw) && (raw.length === 1 || !raw.startsWith('0'))) {
          // Entero puro (Unique, Proyecto, montos enteros): estilo numFmtId=1 ("0") sin notación científica
          cells.push(`<c r="${ref}" s="7"><v>${raw}</v></c>`);
        } else if (/^-?\d+\.\d+$/.test(raw) && raw.length <= 15) {
          cells.push(`<c r="${ref}" s="0"><v>${raw}</v></c>`);
        } else {
          cells.push(`<c r="${ref}" s="0" t="s"><v>${sst.add(raw)}</v></c>`);
        }
      }

      rowsXml.push(
        isHeader
          ? `<row r="1" ht="20" customHeight="1">${cells.join('')}</row>`
          : `<row r="${rowNum}">${cells.join('')}</row>`
      );
    }

    const lastCol = indexToColRef(maxCols - 1);
    const dimRef = `A1:${lastCol}${safeRows.length}`;

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<dimension ref="${dimRef}"/>` +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="15"/>' +
      `<cols>${colsXml}</cols>` +
      `<sheetData>${rowsXml.join('')}</sheetData>` +
      `<autoFilter ref="${dimRef}"/>` +
      '</worksheet>'
    );
  }

  /**
   * Genera el archivo Excel (.xlsx) completo listo para descargar como "<proyecto>.xlsx".
   * Contiene exactamente dos pestañas: "TAB 1" (tabla dinámica) y "TAB2" (datos originales).
   * @param {{ pivot: object, rawRows: string[][], showAuditors?: boolean, filterLabel?: string }} params
   * @returns {Promise<Uint8Array>}
   */
  async function createProjectWorkbook(params) {
    const sst = createSharedStrings();
    const tab1Xml = buildTab1Xml(params.pivot, {
      showAuditors: Boolean(params.showAuditors),
      filterLabel: params.filterLabel || '(Equipos válidos)',
    }, sst);
    const tab2Xml = buildTab2Xml(params.rawRows, sst);

    const contentTypesXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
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
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets>' +
          '<sheet name="TAB 1" sheetId="1" r:id="rId1"/>' +
          '<sheet name="TAB2" sheetId="2" r:id="rId2"/>' +
        '</sheets>' +
      '</workbook>';

    const workbookRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
      '</Relationships>';

    return buildZip([
      { name: '[Content_Types].xml', content: contentTypesXml },
      { name: '_rels/.rels', content: rootRelsXml },
      { name: 'xl/workbook.xml', content: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', content: workbookRelsXml },
      { name: 'xl/styles.xml', content: buildStylesXml() },
      { name: 'xl/sharedStrings.xml', content: sst.toXml() },
      { name: 'xl/worksheets/sheet1.xml', content: tab1Xml },
      { name: 'xl/worksheets/sheet2.xml', content: tab2Xml },
    ]);
  }

  return {
    createProjectWorkbook,
    indexToColRef,
    crc32,
  };
});
