/* 把单元格样式写回 xlsx
 * 做法：先用 SheetJS 生成标准 xlsx，再拆包重建 styles.xml，
 * 给每个单元格的 <c> 打上 s="xfIndex"，并把只有样式没有值的空单元格补进 <row>。
 */

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = (c) => {
  const h = String(c || '').replace('#', '').toUpperCase();
  return /^[0-9A-F]{6}$/.test(h) ? 'FF' + h : 'FF000000';
};

function colIdx(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

const BORDER_STYLE = { thin: 'thin', medium: 'medium', thick: 'thick', double: 'double', dotted: 'dotted', dashed: 'dashed', hair: 'hair', dashDot: 'dashDot', dashDotDot: 'dashDotDot', mediumDashed: 'mediumDashed', mediumDashDot: 'mediumDashDot' };

class StyleRegistry {
  constructor() {
    this.fonts = ['<font><sz val="11"/><color theme="1"/><name val="等线"/></font>'];
    this.fontKeys = new Map([['', 0]]);
    this.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    this.fillKeys = new Map([['', 0]]);
    this.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
    this.borderKeys = new Map([['', 0]]);
    this.numFmts = [];
    this.numFmtKeys = new Map();
    this.nextFmtId = 164;
    this.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    this.xfKeys = new Map([['', 0]]);
  }

  fontId(st) {
    const key = [st.b ? 'b' : '', st.i ? 'i' : '', st.u ? 'u' : '', st.st ? 's' : '',
      st.color || '', st.fs || ''].join('|');
    if (!this.fontKeys.has(key)) {
      if (key === '|||||') return 0;
      let xml = '<font>';
      xml += `<sz val="${st.fs ? (st.fs * 0.75).toFixed(1) : 11}"/>`;
      xml += st.color ? `<color rgb="${hex(st.color)}"/>` : '<color theme="1"/>';
      xml += '<name val="等线"/>';
      if (st.b) xml += '<b/>';
      if (st.i) xml += '<i/>';
      if (st.u) xml += '<u/>';
      if (st.st) xml += '<strike/>';
      xml += '</font>';
      this.fontKeys.set(key, this.fonts.push(xml) - 1);
    }
    return this.fontKeys.get(key);
  }

  fillId(st) {
    const key = st.bg || '';
    if (!key) return 0;
    if (!this.fillKeys.has(key)) {
      const xml = `<fill><patternFill patternType="solid"><fgColor rgb="${hex(key)}"/><bgColor indexed="64"/></patternFill></fill>`;
      this.fillKeys.set(key, this.fills.push(xml) - 1);
    }
    return this.fillKeys.get(key);
  }

  borderId(st) {
    const bd = st.bd;
    if (!bd) return 0;
    const key = JSON.stringify(bd);
    if (!this.borderKeys.has(key)) {
      const side = (v, tag) => {
        if (!v) return `<${tag}/>`;
        const style = BORDER_STYLE[v.s] || 'thin';
        return `<${tag} style="${style}"><color rgb="${hex(v.c || '#9aa1ad')}"/></${tag}>`;
      };
      const xml = `<border>${side(bd.l, 'left')}${side(bd.r, 'right')}${side(bd.t, 'top')}${side(bd.b, 'bottom')}<diagonal/></border>`;
      this.borderKeys.set(key, this.borders.push(xml) - 1);
    }
    return this.borderKeys.get(key);
  }

  numFmtId(st) {
    if (!st.fmt && !st.formatCode) return 0;
    const dec = st.dec != null ? st.dec : (st.fmt === 'percent' || st.fmt === 'currency' || st.fmt === 'number' ? 2 : 0);
    const zeros = '0'.repeat(Math.max(0, dec));
    let code = '';
    if (st.fmt === 'percent') code = dec ? `0.${zeros}%` : '0%';
    else if (st.fmt === 'currency') code = `"${st.sym || '¥'}"#,##0${dec ? '.' + zeros : ''}`;
    else if (st.fmt === 'thousand') code = `#,##0${dec ? '.' + zeros : ''}`;
    else if (st.fmt === 'number') code = dec ? `0.${zeros}` : '0';
    if (st.formatCode) code = st.formatCode;
    if (!code) return 0;

    if (!this.numFmtKeys.has(code)) {
      const id = this.nextFmtId++;
      this.numFmtKeys.set(code, id);
      this.numFmts.push(`<numFmt numFmtId="${id}" formatCode="${esc(code)}"/>`);
    }
    return this.numFmtKeys.get(code);
  }

  xf(st) {
    const key = [this.fontId(st), this.fillId(st), this.borderId(st), this.numFmtId(st), st.al || '', st.wrap ? 1 : 0].join('|');
    if (this.xfKeys.has(key)) return this.xfKeys.get(key);
    const [fontId, fillId, borderId, numFmtId, al, wrap] = key.split('|');
    let xml = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`
      + ` applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1"`;
    if (al || wrap === '1') {
      xml += ' applyAlignment="1"><alignment';
      if (al) xml += ` horizontal="${al === 'center' ? 'center' : al === 'right' ? 'right' : 'left'}"`;
      if (wrap === '1') xml += ' wrapText="1" vertical="center"';
      xml += '/></xf>';
    } else {
      xml += '/>';
    }
    this.xfKeys.set(key, this.xfs.push(xml) - 1);
    return this.xfKeys.get(key);
  }

  toXml() {
    let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="${NS}">`;
    if (this.numFmts.length) x += `<numFmts count="${this.numFmts.length}">${this.numFmts.join('')}</numFmts>`;
    x += `<fonts count="${this.fonts.length}">${this.fonts.join('')}</fonts>`;
    x += `<fills count="${this.fills.length}">${this.fills.join('')}</fills>`;
    x += `<borders count="${this.borders.length}">${this.borders.join('')}</borders>`;
    x += '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>';
    x += `<cellXfs count="${this.xfs.length}">${this.xfs.join('')}</cellXfs>`;
    x += '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>';
    x += '</styleSheet>';
    return x;
  }
}

function withStyle(cellXml, xf) {
  const m = /^<c\b([^>]*?)(\/?)>/.exec(cellXml);
  if (!m) return cellXml;
  const attrs = m[1].replace(/\s+s="[^"]*"/g, '');
  const rest = cellXml.slice(m[0].length);
  return `<c${attrs} s="${xf}"${m[2]}>${rest}`;
}

function cellAddr(xml) {
  const m = /^<c\b[^>]*\br="([A-Z]{1,3})(\d+)"[^>]*>/.exec(xml);
  if (!m) return null;
  return { addr: m[1] + m[2], col: colIdx(m[1]), row: +m[2] };
}

/* 重建 sheetData：给已有单元格打样式，缺的补空单元格/空行 */
function rebuildSheetData(sheetXml, map, reg) {
  sheetXml = sheetXml.replace(/<sheetData\s*\/>/, '<sheetData></sheetData>');
  const open = sheetXml.indexOf('<sheetData');
  if (open < 0) return sheetXml;
  const head = sheetXml.slice(0, open);
  const closeIdx = sheetXml.indexOf('</sheetData>');
  if (closeIdx < 0) return sheetXml;

  const inner = sheetXml.slice(sheetXml.indexOf('>', open) + 1, closeIdx);
  const tail = sheetXml.slice(closeIdx + '</sheetData>'.length);

  const rows = new Map();      // rowNum -> { attrs, cells: Map<col, xml> }
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  let m;
  while ((m = rowRe.exec(inner))) {
    const attrs = m[1] || '';
    const rn = +(/\br="(\d+)"/.exec(attrs) || [, 0])[1];
    const cells = new Map();
    const body = m[2] || '';
    const cellRe = /<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
    let cm;
    while ((cm = cellRe.exec(body))) {
      const info = cellAddr(cm[0]);
      if (info) cells.set(info.col, cm[0]);
    }
    rows.set(rn, { attrs, cells });
  }

  let dirty = false;
  for (const [key, st] of map) {
    const [rs, cs] = key.split(',');
    const rn = +rs + 1, col = +cs;
    if (!st) continue;
    const xf = reg.xf(st);
    let row = rows.get(rn);
    if (!row) { row = { attrs: ` r="${rn}"`, cells: new Map() }; rows.set(rn, row); dirty = true; }
    const existing = row.cells.get(col);
    const addr = colNameOf(col) + rn;
    row.cells.set(col, existing ? withStyle(existing, xf) : `<c r="${addr}" s="${xf}"/>`);
    dirty = true;
  }
  if (!dirty) return sheetXml;

  const body = [...rows.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([rn, row]) => {
      const cells = [...row.cells.entries()].sort((a, b) => a[0] - b[0]).map(x => x[1]).join('');
      const attrs = row.attrs || ` r="${rn}"`;
      return `<row${attrs}>${cells}</row>`;
    }).join('');

  return head + '<sheetData>' + body + '</sheetData>' + tail;
}

function colNameOf(c) {
  let s = '';
  let n = c + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

async function resolveSheetPaths(zip) {
  const map = Object.create(null);
  const wbFile = zip.file('xl/workbook.xml');
  const relFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !relFile) return map;
  const wbXml = await wbFile.async('string');
  const relXml = await relFile.async('string');

  const rels = Object.create(null);
  const relRe = /<Relationship\b[^>]*>/g;
  let m;
  while ((m = relRe.exec(relXml))) {
    const id = /\bId="([^"]+)"/.exec(m[0]);
    const target = /\bTarget="([^"]+)"/.exec(m[0]);
    if (id && target) rels[id[1]] = target[1];
  }

  const shRe = /<sheet\b[^>]*>/g;
  while ((m = shRe.exec(wbXml))) {
    const name = /\bname="([^"]*)"/.exec(m[0]);
    const rid = /\br:id="([^"]+)"/.exec(m[0]);
    if (!name || !rid) continue;
    let target = rels[rid[1]];
    if (!target) continue;
    target = target.replace(/\\/g, '/').replace(/^\//, '');
    if (!target.startsWith('xl/')) target = 'xl/' + target;
    const decoded = name[1].replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
    map[decoded] = target;
  }
  return map;
}

/**
 * @param {ArrayBuffer} buf   SheetJS 生成的 xlsx
 * @param {Object<string, Map<string, object>>} sheetStyles  表名 → Map<'r,c', style>
 */
export async function restyleXlsx(buf, sheetStyles) {
  const zip = await JSZip.loadAsync(buf);
  const reg = new StyleRegistry();
  const paths = await resolveSheetPaths(zip);

  let patched = 0;
  for (const name of Object.keys(sheetStyles)) {
    const map = sheetStyles[name];
    const p = paths[name];
    if (!map?.size) continue;
    if (!p) throw new Error('未能匹配工作表，已停止导出以免丢失格式。');
    const f = zip.file(p);
    if (!f) throw new Error('工作表内容缺失，已停止导出。');
    const xml = await f.async('string');
    const next = rebuildSheetData(xml, map, reg);
    if (next !== xml) { zip.file(p, next); patched++; }
  }
  if (!patched) return buf;

  zip.file('xl/styles.xml', reg.toXml());
  return zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
}
