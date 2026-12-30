// Lector 100% local y sin dependencias externas de archivos .xlsx y .csv de iinvision.
// Usa el directorio central ZIP + DecompressionStream('deflate-raw') en navegador (o zlib en Node.js).
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.AutSuperXlsx = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const SIG_EOCD = 0x06054b50;
  const SIG_CDH = 0x02014b50;
  const SIG_LFH = 0x04034b50;
  const UTF8_DECODER = new TextDecoder('utf-8');

  /**
   * Decodifica entidades XML básicas y numéricas.
   * @param {string} str
   * @returns {string}
   */
  function decodeXmlEntities(str) {
    if (!str || str.indexOf('&') === -1) return str || '';
    return str
      .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
      .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
      .replace(/&apos;/g, "'")
      .replace(/&quot;/g, '"')
      .replace(/&gt;/g, '>')
      .replace(/&lt;/g, '<')
      .replace(/&amp;/g, '&');
  }

  /**
   * Descomprime bytes DEFLATE raw (método 8 de ZIP) en navegador o Node.js.
   * @param {Uint8Array} bytes
   * @returns {Promise<Uint8Array>}
   */
  async function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'function') {
      const ds = new DecompressionStream('deflate-raw');
      const writer = ds.writable.getWriter();
      writer.write(bytes);
      writer.close();
      const chunks = [];
      const reader = ds.readable.getReader();
      let total = 0;
      for (;;) {
        const { value, done } = await reader.read();
        if (done) break;
        chunks.push(value);
        total += value.byteLength;
      }
      const out = new Uint8Array(total);
      let offset = 0;
      for (const c of chunks) {
        out.set(c, offset);
        offset += c.byteLength;
      }
      return out;
    }
    if (typeof require === 'function') {
      const zlib = require('zlib');
      const buf = zlib.inflateRawSync(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
      return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
    }
    throw new Error('Entorno sin soporte para descomprimir archivos ZIP (deflate-raw).');
  }

  /**
   * Lee el índice de entradas de un archivo ZIP a partir de su directorio central.
   * @param {Uint8Array} data
   * @returns {Map<string, { method: number, compSize: number, uncompSize: number, lfhOffset: number }>}
   */
  function indexZip(data) {
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const minPos = Math.max(0, data.byteLength - 65557);
    let eocdPos = -1;
    for (let i = data.byteLength - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === SIG_EOCD) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos === -1) {
      // Detectar firma OLE2 (archivos .xls antiguos 97-2003 o .xlsx protegidos con contraseña)
      if (data.byteLength >= 8 && view.getUint32(0, true) === 0xe011cfd0) {
        throw new Error('Este archivo es Excel antiguo (.xls) o está protegido con contraseña. Guárdalo como .xlsx normal desde Excel.');
      }
      throw new Error('El archivo no es un Excel (.xlsx) válido.');
    }

    const totalEntries = view.getUint16(eocdPos + 10, true);
    const cdOffset = view.getUint32(eocdPos + 16, true);
    const entries = new Map();

    let pos = cdOffset;
    for (let i = 0; i < totalEntries; i++) {
      if (pos + 46 > data.byteLength || view.getUint32(pos, true) !== SIG_CDH) {
        throw new Error('Directorio central ZIP dañado o incompleto.');
      }
      const method = view.getUint16(pos + 10, true);
      const compSize = view.getUint32(pos + 20, true);
      const uncompSize = view.getUint32(pos + 24, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const lfhOffset = view.getUint32(pos + 42, true);
      const name = UTF8_DECODER.decode(data.subarray(pos + 46, pos + 46 + nameLen));
      entries.set(name, { method, compSize, uncompSize, lfhOffset });
      pos += 46 + nameLen + extraLen + commentLen;
    }

    return entries;
  }

  /**
   * Normaliza rutas relativas ZIP (ej. "xl/../xl/worksheets/sheet1.xml" -> "xl/worksheets/sheet1.xml").
   * @param {string} p
   * @returns {string}
   */
  function normalizeZipPath(p) {
    const segs = String(p || '').replace(/\\/g, '/').replace(/^\/+/, '').split('/');
    const out = [];
    for (const s of segs) {
      if (!s || s === '.') continue;
      if (s === '..') out.pop();
      else out.push(s);
    }
    return out.join('/');
  }

  /**
   * Extrae una entrada de texto UTF-8 de un ZIP previamente indexado (con respaldo sin distinción de mayúsculas).
   * @param {Uint8Array} data
   * @param {Map} entries
   * @param {string} path
   * @returns {Promise<string|null>}
   */
  async function readZipText(data, entries, path) {
    const norm = normalizeZipPath(path);
    let entry = entries.get(norm);
    if (!entry) {
      const lower = norm.toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase() === lower) {
          entry = v;
          break;
        }
      }
    }
    if (!entry) return null;
    const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const off = entry.lfhOffset;
    if (off + 30 > data.byteLength || view.getUint32(off, true) !== SIG_LFH) {
      throw new Error(`Encabezado local ZIP inválido para ${path}`);
    }
    const nameLen = view.getUint16(off + 26, true);
    const extraLen = view.getUint16(off + 28, true);
    const start = off + 30 + nameLen + extraLen;
    const raw = data.subarray(start, start + entry.compSize);

    let unpacked;
    if (entry.method === 0) {
      unpacked = raw;
    } else if (entry.method === 8) {
      unpacked = await inflateRaw(raw);
    } else {
      throw new Error(`Método de compresión ZIP no soportado (${entry.method}) en ${path}`);
    }
    return UTF8_DECODER.decode(unpacked);
  }

  /**
   * Extrae atributos de una etiqueta XML de apertura.
   * @param {string} attrsStr
   * @returns {Record<string, string>}
   */
  function parseAttrs(attrsStr) {
    const out = {};
    const re = /([A-Za-z0-9_:-]+)\s*=\s*"([^"]*)"/g;
    let m;
    while ((m = re.exec(attrsStr)) !== null) {
      out[m[1]] = decodeXmlEntities(m[2]);
    }
    return out;
  }

  /**
   * Parsea xl/sharedStrings.xml a un arreglo de cadenas.
   * @param {string|null} xml
   * @returns {string[]}
   */
  function parseSharedStrings(xml) {
    if (!xml) return [];
    const list = [];
    const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let m;
    while ((m = siRe.exec(xml)) !== null) {
      const inner = m[1];
      let text = '';
      let tm;
      tRe.lastIndex = 0;
      while ((tm = tRe.exec(inner)) !== null) {
        text += decodeXmlEntities(tm[1]);
      }
      list.push(text);
    }
    return list;
  }

  const COL_INDEX_CACHE = new Map();

  /**
   * Convierte una referencia de celda Excel ("A1", "AB12") a índice de columna base 0 (con caché por letra).
   * @param {string} ref
   * @returns {number}
   */
  function colRefToIndex(ref) {
    const m = /^([A-Z]+)/i.exec(ref || '');
    if (!m) return -1;
    const letters = m[1].toUpperCase();
    const cached = COL_INDEX_CACHE.get(letters);
    if (cached !== undefined) return cached;
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    const result = idx - 1;
    COL_INDEX_CACHE.set(letters, result);
    return result;
  }

  /**
   * Parsea el XML de una hoja (xl/worksheets/sheetN.xml) en una matriz de filas.
   * Evita crear objetos de atributos por celda para leer 1,000+ filas en milisegundos.
   * @param {string} xml
   * @param {string[]} sharedStrings
   * @returns {string[][]}
   */
  function parseWorksheet(xml, sharedStrings) {
    const rows = [];
    const rowRe = /<row\b[^>]*>([\s\S]*?)<\/row>/g;
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    const refRe = /\br="([A-Za-z]+)\d+"/;
    const typeRe = /\bt="([^"]+)"/;
    const vRe = /<v\b[^>]*>([\s\S]*?)<\/v>/;
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;

    let rm;
    while ((rm = rowRe.exec(xml)) !== null) {
      const rowXml = rm[1];
      const cells = [];
      let fallbackCol = 0;
      let hasData = false;

      cellRe.lastIndex = 0;
      let cm;
      while ((cm = cellRe.exec(rowXml)) !== null) {
        const attrStr = cm[1];
        const body = cm[2] || '';
        const refMatch = refRe.exec(attrStr);
        const colIdx = refMatch ? colRefToIndex(refMatch[1]) : fallbackCol;
        fallbackCol = colIdx + 1;
        if (colIdx < 0) continue;

        const typeMatch = typeRe.exec(attrStr);
        const type = typeMatch ? typeMatch[1] : 'n';
        let val = '';
        if (type === 's') {
          const vm = vRe.exec(body);
          if (vm) {
            const si = parseInt(vm[1], 10);
            val = si >= 0 && si < sharedStrings.length ? sharedStrings[si] : '';
          }
        } else if (type === 'inlineStr') {
          tRe.lastIndex = 0;
          let tm;
          while ((tm = tRe.exec(body)) !== null) {
            val += decodeXmlEntities(tm[1]);
          }
        } else if (type === 'b') {
          const vm = vRe.exec(body);
          val = vm && vm[1].trim() === '1' ? 'TRUE' : 'FALSE';
        } else if (body) {
          const vm = vRe.exec(body);
          val = vm ? decodeXmlEntities(vm[1]) : '';
        }

        if (val !== '') hasData = true;
        cells[colIdx] = val;
      }

      if (hasData) {
        for (let i = 0; i < cells.length; i++) {
          if (cells[i] === undefined) cells[i] = '';
        }
        rows.push(cells);
      }
    }
    return rows;
  }

  /**
   * Normaliza un nombre de encabezado para evaluar si una hoja corresponde al listado de iinvision.
   * @param {string} s
   * @returns {string}
   */
  function normHeader(s) {
    return String(s || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim();
  }

  /**
   * Puntúa qué tan probable es que una hoja sea la tabla de equipos de iinvision (y no una tabla dinámica).
   * @param {string[][]} rows
   * @returns {number}
   */
  function scoreIinvisionSheet(rows) {
    if (!rows || rows.length < 2) return 0;
    const headers = rows[0].map(normHeader);
    let score = 0;
    if (headers.some((h) => h === 'unique #' || h === 'unico' || h === 'unique')) score += 100;
    if (headers.some((h) => h === 'project #' || h === 'proyecto' || h === 'project')) score += 80;
    if (headers.some((h) => h === 'condition' || h === 'condicion' || h === 'audited condition' || h === 'estado auditado')) score += 60;
    if (headers.some((h) => h === 'auditor')) score += 50;
    if (headers.some((h) => h === 'product type' || h === 'tipo de producto')) score += 40;
    if (rows[0].length >= 10) score += 20;
    return score;
  }

  /**
   * Lee todas las hojas de un archivo .xlsx y selecciona automáticamente la hoja de datos de iinvision.
   * @param {ArrayBuffer|Uint8Array} input
   * @returns {Promise<{ sheetName: string, sheetNames: string[], rows: string[][], sheets: Record<string, string[][]> }>}
   */
  async function parseXlsx(input) {
    const data = input instanceof Uint8Array ? input : new Uint8Array(input);
    const entries = indexZip(data);

    const [wbXml, relsXml, sstXml] = await Promise.all([
      readZipText(data, entries, 'xl/workbook.xml'),
      readZipText(data, entries, 'xl/_rels/workbook.xml.rels'),
      readZipText(data, entries, 'xl/sharedStrings.xml'),
    ]);
    if (!wbXml || !relsXml) {
      throw new Error('Estructura interna del archivo .xlsx incompleta.');
    }

    const sharedStrings = parseSharedStrings(sstXml);
    const relMap = {};
    const relRe = /<Relationship\b([^>]*?)\/?>/g;
    let relm;
    while ((relm = relRe.exec(relsXml)) !== null) {
      const attrs = parseAttrs(relm[1]);
      if (attrs.Id && attrs.Target) {
        let target = attrs.Target.replace(/^\/+/, '');
        if (!target.startsWith('xl/')) target = 'xl/' + target;
        relMap[attrs.Id] = target;
      }
    }

    const sheetSpecs = [];
    const sheetRe = /<sheet\b([^>]*?)\/?>/g;
    let shm;
    while ((shm = sheetRe.exec(wbXml)) !== null) {
      const attrs = parseAttrs(shm[1]);
      const name = attrs.name || `Sheet${sheetSpecs.length + 1}`;
      const rid = attrs['r:id'] || attrs.id;
      const target = relMap[rid];
      if (!target) continue;
      sheetSpecs.push({ name, target });
    }

    const sheetXmls = await Promise.all(sheetSpecs.map((s) => readZipText(data, entries, s.target)));
    const sheets = {};
    const sheetNames = [];
    for (let i = 0; i < sheetSpecs.length; i++) {
      const xml = sheetXmls[i];
      if (!xml) continue;
      const name = sheetSpecs[i].name;
      sheetNames.push(name);
      sheets[name] = parseWorksheet(xml, sharedStrings);
    }

    if (!sheetNames.length) {
      throw new Error('No se encontró ninguna hoja de cálculo en el archivo.');
    }

    // Elegir la mejor hoja: primero por encabezados de iinvision, luego por tamaño.
    let bestName = sheetNames[0];
    let bestScore = -1;
    for (const name of sheetNames) {
      const rows = sheets[name];
      const sc = scoreIinvisionSheet(rows) * 10000 + rows.length;
      if (sc > bestScore) {
        bestScore = sc;
        bestName = name;
      }
    }

    return {
      sheetName: bestName,
      sheetNames,
      rows: sheets[bestName],
      sheets,
    };
  }

  /**
   * Parsea texto CSV o TSV (respaldo si el usuario importa un archivo delimitado).
   * @param {string} text
   * @returns {string[][]}
   */
  function parseDelimitedText(text) {
    const clean = String(text || '').replace(/^\uFEFF/, '');
    const firstLine = clean.split(/\r?\n/, 1)[0] || '';
    const tabCount = (firstLine.match(/\t/g) || []).length;
    const semiCount = (firstLine.match(/;/g) || []).length;
    const commaCount = (firstLine.match(/,/g) || []).length;
    const sep = tabCount >= semiCount && tabCount >= commaCount && tabCount > 0
      ? '\t'
      : semiCount > commaCount
        ? ';'
        : ',';

    const rows = [];
    let row = [];
    let cell = '';
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      if (inQuotes) {
        if (ch === '"') {
          if (clean[i + 1] === '"') {
            cell += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          cell += ch;
        }
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === sep) {
        row.push(cell);
        cell = '';
      } else if (ch === '\r') {
        if (clean[i + 1] === '\n') i++;
        row.push(cell);
        if (row.some((v) => v.trim() !== '')) rows.push(row);
        row = [];
        cell = '';
      } else if (ch === '\n') {
        row.push(cell);
        if (row.some((v) => v.trim() !== '')) rows.push(row);
        row = [];
        cell = '';
      } else {
        cell += ch;
      }
    }
    row.push(cell);
    if (row.some((v) => v.trim() !== '')) rows.push(row);
    return rows;
  }

  return {
    parseXlsx,
    parseDelimitedText,
    colRefToIndex,
    decodeXmlEntities,
    scoreIinvisionSheet,
  };
});
