/* 表格的文件读写和数据约束。只处理数据，不读写 DOM。 */
import { readXlsxStyles } from './xlsx-style.js';
import { restyleXlsx } from './xlsx-write.js';

// 限制实际编辑范围，而非 Excel 的 !ref 声明。一些模板只给末列设置了空白格式。
export const ROWS = 5000;
export const COLS = 256;
const MAX_CELLS = 500000;
const LIMIT_MESSAGE = '当前仅支持每表 5000 行、256 列，每个工作簿最多 50 万个有效或带样式的单元格。请先拆分表格再打开，以免丢失内容。';

export function newSheet(name) {
  return { name, cells: [], merges: [], cols: {} };
}

export function gridSize(sheet) {
  const size = { rows: sheet.cells.length, cols: 0 };
  for (const row of sheet.cells) if (row) size.cols = Math.max(size.cols, row.length);
  for (const m of sheet.merges) {
    size.rows = Math.max(size.rows, m.r + m.rs);
    size.cols = Math.max(size.cols, m.c + m.cs);
  }
  return size;
}

// 设备编号、手机号、长序列号、含无效千分符的文本均保留原文。
export function parseValue(text) {
  if (!/^-?(?:0|[1-9]\d*|[1-9]\d{0,2}(?:,\d{3})+)(?:\.\d+)?$/.test(text)) return text;
  const literal = text.replace(/,/g, '');
  if (literal.replace(/\D/g, '').length > 15) return text;
  const n = Number(literal);
  return Number.isFinite(n) ? n : text;
}

export function quoteField(value, separator) {
  const text = String(value ?? '');
  if (text.includes(separator) || /["\r\n]/.test(text)) return '"' + text.replace(/"/g, '""') + '"';
  return text;
}

function decodeText(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); }
  catch { return new TextDecoder('gb18030').decode(bytes); }
}

// 同一解析器用于文件和多单元格粘贴，支持字段内的引号、换行和末行无换行符。
export function parseDelimited(text, separator, offsetR = 0, offsetC = 0) {
  const rows = [];
  let row = [], value = '', quoted = false, count = 0;
  function endField() {
    if (rows.length + offsetR >= ROWS || row.length + offsetC >= COLS || ++count > MAX_CELLS) {
      throw new Error(LIMIT_MESSAGE);
    }
    row.push(value);
    value = '';
  }
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch !== '"') value += ch;
      else if (text[i + 1] === '"') { value += '"'; i++; }
      else quoted = false;
    } else if (ch === '"' && value === '') quoted = true;
    else if (ch === separator) endField();
    else if (ch === '\r' || ch === '\n') {
      endField();
      rows.push(row);
      row = [];
      if (ch === '\r' && text[i + 1] === '\n') i++;
    } else value += ch;
  }
  if (quoted) throw new Error('文本中有未闭合的引号，请检查原始文件。');
  if (row.length || text.length && !/[\r\n]$/.test(text)) {
    endField();
    rows.push(row);
  }
  return rows;
}

function readTextSheet(bytes, tabSeparated) {
  const sheet = newSheet('Sheet1');
  let text = decodeText(bytes);
  const spec = /^sep=(.)\r?\n/i.exec(text);
  if (spec) text = text.slice(spec[0].length);
  const firstLine = text.split(/\r?\n/, 1)[0].replace(/"(?:[^"]|"")*"/g, '');
  const delimiter = tabSeparated ? '\t' : spec ? spec[1] :
    firstLine.includes(',') ? ',' : firstLine.includes('\t') ? '\t' : firstLine.includes(';') ? ';' : ',';
  const matrix = parseDelimited(text, delimiter);
  sheet.cells = matrix.map(row => row.map(v => v === '' ? null : { v: parseValue(v) }));
  return { sheets: [sheet], date1904: false, warnings: [] };
}

function readMerges(raw) {
  let area = 0;
  return (raw || []).map(({ s, e }) => {
    const rs = e.r - s.r + 1, cs = e.c - s.c + 1;
    area += rs * cs;
    if (rs < 1 || cs < 1 || s.r < 0 || s.c < 0 || e.r >= ROWS || e.c >= COLS || area > ROWS * COLS) {
      throw new Error('存在异常或超出编辑范围的合并区域。请在原表中取消合并后重试。');
    }
    return { r: s.r, c: s.c, rs, cs };
  });
}

export async function readWorkbook(buffer, name, mime = '') {
  const bytes = new Uint8Array(buffer);
  if (/\.(csv|tsv)$/i.test(name) || /^text\/(?:csv|tab-separated-values)/i.test(mime)) {
    return readTextSheet(bytes, /\.tsv$/i.test(name) || /tab-separated-values/i.test(mime));
  }
  const zipped = bytes[0] === 0x50 && bytes[1] === 0x4b;
  if (/\.(xlsx|xlsm)$/i.test(name) && !zipped) {
    throw new Error('此文件不是有效的 Excel 工作簿，请检查是否损坏、加密或下载到了登录页。');
  }
  let wb;
  try {
    wb = XLSX.read(bytes, {
      type: 'array', cellFormula: true, cellStyles: true, cellNF: true,
      cellDates: false, sheetStubs: true, cellHTML: false
    });
  } catch {
    throw new Error('无法解析表格，请确认文件可正常打开，且未加密。');
  }
  if (!wb.SheetNames.length) throw new Error('工作簿中没有可打开的工作表。');
  const warnings = new Set();
  let count = 0;
  const sheets = wb.SheetNames.map(sn => {
    const ws = wb.Sheets[sn];
    if (!ws) throw new Error('工作表读取不完整，请检查源文件。');
    const sheet = newSheet(sn);
    sheet.merges = readMerges(ws['!merges']);
    (ws['!cols'] || []).slice(0, COLS).forEach((col, i) => {
      if (col?.wpx) sheet.cols[i] = Math.min(1000, Math.max(24, Math.round(col.wpx)));
    });
    // 保留日期序列和原始数字格式。日期不转成受系统区域影响的字符串。
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue;
      const src = ws[addr];
      if (!src || (!src.f && (src.t === 'z' || src.v == null))) continue;
      const { r, c } = XLSX.utils.decode_cell(addr);
      if (r < 0 || c < 0 || r >= ROWS || c >= COLS || ++count > MAX_CELLS) throw new Error(LIMIT_MESSAGE);
      const cell = {};
      if (src.f) cell.f = src.f;
      if (src.v != null) cell.v = src.v;
      if (src.t === 'e') cell.error = src.w || '#VALUE!';
      if (src.z && src.z !== 'General') cell.s = { formatCode: src.z };
      (sheet.cells[r] ??= [])[c] = cell;
    }
    return sheet;
  });
  if (zipped) {
    let styles;
    try { styles = await readXlsxStyles(buffer); }
    catch { warnings.add('部分格式无法读取，请核对导出副本。'); }
    for (const sheet of sheets) {
      const map = styles?.sheets[sheet.name];
      if (!map) continue;
      for (const [key, st] of map) {
        const [r, c] = key.split(',').map(Number);
        if (r < 0 || c < 0 || r >= ROWS || c >= COLS) {
          warnings.add('超出编辑范围的空白格式不保留。');
          continue;
        }
        const row = sheet.cells[r] ??= [];
        if (!row[c] && ++count > MAX_CELLS) throw new Error(LIMIT_MESSAGE);
        const cell = row[c] ??= {};
        cell.s = cell.s ? { ...st, ...cell.s } : st;
      }
    }
  }
  return { sheets, date1904: !!wb.Workbook?.WBProps?.date1904, warnings: [...warnings] };
}

// 将公式转换为 Excel 对应的缓存值类型。无法在本地求值时保留表达式和已有缓存。
const ERROR_CODES = { '#DIV/0!': 7, '#VALUE!': 15, '#REF!': 23, '#NUM!': 36, '#N/A': 42 };

function encodeCell(cell, getValue) {
  let v = cell.v;
  if (cell.f) {
    try { v = getValue(); }
    catch (error) {
      const code = ERROR_CODES[error.tag];
      if (code != null) return { f: cell.f, t: 'e', v: code };
      return { f: cell.f, ...(v == null ? { t: 'n' } : encodeCell({ v, error: cell.error })) };
    }
  } else if (cell.error) return { t: 'e', v };
  if (v == null && !cell.f) return null;
  const t = typeof v === 'boolean' ? 'b' : typeof v === 'number' && Number.isFinite(v) ? 'n' : 's';
  const encoded = { t, v: t === 's' ? String(v ?? '') : v };
  if (cell.f) encoded.f = cell.f;
  return encoded;
}

export async function writeWorkbook(sheets, date1904, valueOf) {
  const wb = XLSX.utils.book_new();
  wb.Workbook = { WBProps: { date1904 } };
  const maps = Object.create(null);
  for (const sheet of sheets) {
    const ws = {};
    const { rows, cols } = gridSize(sheet);
    const map = new Map();
    sheet.cells.forEach((row, r) => row?.forEach((cell, c) => {
      if (!cell) return;
      const encoded = encodeCell(cell, () => valueOf(r, c, sheet.name));
      if (encoded) ws[XLSX.utils.encode_cell({ r, c })] = encoded;
      if (cell.s && Object.keys(cell.s).length) map.set(r + ',' + c, cell.s);
    }));
    ws['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 }, e: { r: Math.max(0, rows - 1), c: Math.max(0, cols - 1) }
    });
    ws['!merges'] = sheet.merges.map(m => ({
      s: { r: m.r, c: m.c }, e: { r: m.r + m.rs - 1, c: m.c + m.cs - 1 }
    }));
    ws['!cols'] = Array.from({ length: cols }, (_, i) => ({ wpx: sheet.cols[i] || 88 }));
    XLSX.utils.book_append_sheet(wb, ws, sheet.name);
    if (map.size) maps[sheet.name] = map;
  }
  const bytes = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return Object.keys(maps).length ? restyleXlsx(bytes, maps) : bytes;
}
