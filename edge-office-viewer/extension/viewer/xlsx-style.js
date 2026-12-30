/* 读取 xlsx 的内置单元格样式（字体/颜色/填充/边框/数字格式/对齐）
 * SheetJS 社区版不解析样式，这里直接拆包读 styles.xml + sheetN.xml。
 */

const INDEXED = (
  '000000,FFFFFF,FF0000,00FF00,0000FF,FFFF00,FF00FF,00FFFF,' +
  '000000,FFFFFF,FF0000,00FF00,0000FF,FFFF00,FF00FF,00FFFF,' +
  '800000,008000,000080,808000,800080,008080,C0C0C0,808080,' +
  '9999FF,993366,FFFFCC,CCFFFF,660066,FF8080,0066CC,CCCCFF,' +
  '000080,FF00FF,FFFF00,00FFFF,800080,800000,008080,0000FF,' +
  '00CCFF,CCFFFF,CCFFCC,FFFF99,99CCFF,FF99CC,CC99FF,FFCC99,' +
  '3366FF,33CCCC,99CC00,FFCC00,FF9900,FF6600,666699,969696,' +
  '003366,339966,003300,333300,993300,993366,333399,333333'
).split(',');

const BUILTIN_FMT = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'yyyy/m/d', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy',
  18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
  22: 'yyyy/m/d h:mm', 37: '#,##0;(#,##0)', 38: '#,##0;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@'
};

const BORDER_W = { hair: '1px', thin: '1px', medium: '2px', thick: '3px', double: '3px', mediumDashed: '2px', dashDot: '1px', dashDotDot: '1px', mediumDashDot: '2px' };

export function borderCss(bd) {
  let out = '';
  const sides = [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left']];
  for (const [k, cssSide] of sides) {
    const v = bd[k];
    if (!v) continue;
    const w = BORDER_W[v.s] || '1px';
    let style = 'solid';
    if (/dot/i.test(v.s)) style = 'dotted';
    else if (/dash/i.test(v.s)) style = 'dashed';
    else if (v.s === 'double') style = 'double';
    out += `border-${cssSide}:${w} ${style} ${v.c || '#9aa1ad'};`;
  }
  return out;
}

function parseXml(str) {
  try {
    const doc = new DOMParser().parseFromString(str, 'application/xml');
    if (doc.getElementsByTagNameNS('*', 'parsererror').length) return null;
    return doc;
  } catch (e) { return null; }
}

function relId(el) {
  for (const a of el.attributes) {
    if (a.localName === 'id') return a.value;
  }
  return null;
}

function normalizePath(target) {
  let t = String(target || '').replace(/\\/g, '/');
  if (t.startsWith('/')) t = t.slice(1);
  if (!t.startsWith('xl/')) t = 'xl/' + t;
  return t;
}

function applyTint(hex, tint) {
  if (!tint || !hex) return hex;
  const h = hex.replace('#', '');
  const num = parseInt(h, 16);
  let r = (num >> 16) & 255, g = (num >> 8) & 255, b = num & 255;
  const f = (c) => {
    const v = tint < 0 ? c * (1 + tint) : c * (1 - tint) + 255 * tint;
    return Math.max(0, Math.min(255, Math.round(v)));
  };
  r = f(r); g = f(g); b = f(b);
  return '#' + [r, g, b].map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase();
}

function resolveColor(el, theme) {
  if (!el) return null;
  const rgb = el.getAttribute('rgb');
  if (rgb && /^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(rgb)) {
    const h = rgb.length === 8 ? rgb.slice(2) : rgb;
    return '#' + h.toUpperCase();
  }
  const th = el.getAttribute('theme');
  if (th != null && theme) {
    const base = theme[+th];
    if (base) return applyTint(base, parseFloat(el.getAttribute('tint') || '0'));
  }
  const idx = el.getAttribute('indexed');
  if (idx != null) {
    const h = INDEXED[+idx];
    if (h) return '#' + h;
  }
  return null;
}

function readTheme(doc) {
  if (!doc) return null;
  const scheme = doc.getElementsByTagNameNS('*', 'clrScheme')[0];
  if (!scheme) return null;
  const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const out = [];
  for (const key of order) {
    const el = scheme.getElementsByTagNameNS('*', key)[0];
    if (!el) { out.push(null); continue; }
    const srgb = el.getElementsByTagNameNS('*', 'srgbClr')[0];
    const sys = el.getElementsByTagNameNS('*', 'sysClr')[0];
    const value = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
    out.push(/^[0-9a-f]{6}$/i.test(value) ? '#' + value.toUpperCase() : null);
  }
  return out;
}

function readFont(el, theme) {
  const f = { size: null, color: null, b: false, i: false, u: false, strike: false, name: null };
  for (const ch of el.children) {
    switch (ch.localName) {
      case 'sz': f.size = parseFloat(ch.getAttribute('val')); break;
      case 'b': f.b = ch.getAttribute('val') !== '0'; break;
      case 'i': f.i = ch.getAttribute('val') !== '0'; break;
      case 'u': f.u = (ch.getAttribute('val') || 'single') !== 'none'; break;
      case 'strike': f.strike = ch.getAttribute('val') !== '0'; break;
      case 'color': f.color = resolveColor(ch, theme); break;
      case 'name': f.name = ch.getAttribute('val'); break;
      default: break;
    }
  }
  return f;
}

function readFill(el, theme) {
  const pf = el.getElementsByTagNameNS('*', 'patternFill')[0];
  if (!pf) return null;
  const type = pf.getAttribute('patternType');
  if (!type || type === 'none' || type === 'gray125') return null;
  const fg = pf.getElementsByTagNameNS('*', 'fgColor')[0];
  return fg ? resolveColor(fg, theme) : null;
}

function readBorder(el, theme) {
  const out = {};
  for (const [tag, key] of [['top', 't'], ['right', 'r'], ['bottom', 'b'], ['left', 'l']]) {
    const side = el.getElementsByTagNameNS('*', tag)[0];
    if (!side) continue;
    const style = side.getAttribute('style');
    if (!style || style === 'none') continue;
    const c = side.getElementsByTagNameNS('*', 'color')[0];
    out[key] = { s: style, c: resolveColor(c, theme) };
  }
  return Object.keys(out).length ? out : null;
}

/* 数字格式归类 */
export function classifyFormat(code) {
  if (!code || code === 'General') return null;
  const lit = code.replace(/"[^"]*"/g, '""').replace(/\[[^\]]*\]/g, '');
  const decimals = (lit.match(/\.(0+)/) || [, ''])[1].length;
  if (/(y{2,}|d{1,2}\/|h{1,2}:|mm:ss|m\/d)/i.test(lit) && !/%/.test(lit)) return { kind: 'date' };
  if (/%/.test(lit)) return { kind: 'percent', decimals };
  if (/[¥￥]|CNY|\$/.test(code)) return { kind: 'currency', decimals: decimals || 2, symbol: /[¥￥]/.test(code) ? '¥' : '$' };
  if (/#,##/.test(lit)) return { kind: 'thousand', decimals };
  if (/0\.0/.test(lit)) return { kind: 'number', decimals };
  if (/^[0#]+$/.test(lit.trim())) return { kind: 'number', decimals: 0 };
  return null;
}

function parseStyles(doc, theme) {
  const numFmts = {};
  for (const n of doc.getElementsByTagNameNS('*', 'numFmt')) {
    numFmts[+n.getAttribute('numFmtId')] = n.getAttribute('formatCode') || '';
  }
  const fonts = [...doc.getElementsByTagNameNS('*', 'font')].map(f => readFont(f, theme));
  const fills = [...doc.getElementsByTagNameNS('*', 'fill')].map(f => readFill(f, theme));
  const borders = [...doc.getElementsByTagNameNS('*', 'border')].map(b => readBorder(b, theme));

  const cx = doc.getElementsByTagNameNS('*', 'cellXfs')[0];
  const xfNodes = cx ? [...cx.getElementsByTagNameNS('*', 'xf')] : [];
  const xfs = xfNodes.map(xf => {
    const st = {};
    const font = fonts[+(xf.getAttribute('fontId') || 0)];
    if (font) {
      if (font.b) st.b = 1;
      if (font.i) st.i = 1;
      if (font.u) st.u = 1;
      if (font.strike) st.st = 1;
      if (font.color) st.color = font.color;
      if (font.size > 0 && Math.abs(font.size - 11) > 0.3) st.fs = Math.min(250, Math.round(font.size * 96 / 72));
    }
    const fill = fills[+(xf.getAttribute('fillId') || 0)];
    if (fill) st.bg = fill;
    const bd = borders[+(xf.getAttribute('borderId') || 0)];
    if (bd) st.bd = bd;

    const al = xf.getElementsByTagNameNS('*', 'alignment')[0];
    if (al) {
      const h = al.getAttribute('horizontal');
      if (h === 'center' || h === 'centerContinuous') st.al = 'center';
      else if (h === 'right') st.al = 'right';
      else if (h === 'left') st.al = 'left';
      if (/^(1|true)$/i.test(al.getAttribute('wrapText'))) st.wrap = 1;
    }

    const fmtId = +(xf.getAttribute('numFmtId') || 0);
    const code = numFmts[fmtId] || BUILTIN_FMT[fmtId] || '';
    if (code && code !== 'General') st.formatCode = code;
    const cls = classifyFormat(code);
    if (cls && cls.kind !== 'date') {
      st.fmt = cls.kind;
      if (cls.decimals != null) st.dec = Math.min(20, cls.decimals);
      if (cls.symbol) st.sym = cls.symbol;
    }
    return Object.keys(st).length ? st : null;
  });

  const defaultFont = fonts[0] || { size: 11 };
  return { xfs, defaultFontSize: defaultFont.size || 11 };
}

function colIdx(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function parseSheetCells(doc, xfs) {
  const map = new Map();
  if (!doc) return map;
  for (const c of doc.getElementsByTagNameNS('*', 'c')) {
    const ref = c.getAttribute('r');
    if (!ref) continue;
    if (!c.hasAttribute('s')) continue;
    const idx = +c.getAttribute('s');
    const st = xfs[idx];
    if (!st) continue;
    const m = /^([A-Za-z]{1,3})([0-9]{1,7})$/.exec(ref);
    if (!m) continue;
    map.set((+m[2] - 1) + ',' + colIdx(m[1]), st);
  }
  return map;
}

/**
 * @returns {{available:boolean, sheets:Object<string, Map<string,object>>, defaultFontSize:number}}
 */
export async function readXlsxStyles(arrayBuffer) {
  const out = { available: false, sheets: Object.create(null), defaultFontSize: 11 };
  let zip;
  try { zip = await JSZip.loadAsync(arrayBuffer); } catch (e) { return out; }
  const stylesFile = zip.file('xl/styles.xml');
  if (!stylesFile) return out;

  const stylesDoc = parseXml(await stylesFile.async('string'));
  if (!stylesDoc) return out;
  const themeFile = zip.file('xl/theme/theme1.xml');
  const theme = themeFile ? readTheme(parseXml(await themeFile.async('string'))) : null;

  const { xfs, defaultFontSize } = parseStyles(stylesDoc, theme);
  out.defaultFontSize = defaultFontSize;
  out.available = true;

  const wbFile = zip.file('xl/workbook.xml');
  const relFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !relFile) return out;

  const wbDoc = parseXml(await wbFile.async('string'));
  const relDoc = parseXml(await relFile.async('string'));
  if (!wbDoc || !relDoc) return out;

  const relMap = Object.create(null);
  for (const r of relDoc.getElementsByTagNameNS('*', 'Relationship')) {
    relMap[r.getAttribute('Id')] = r.getAttribute('Target');
  }

  for (const sh of wbDoc.getElementsByTagNameNS('*', 'sheet')) {
    const name = sh.getAttribute('name');
    const target = relMap[relId(sh)];
    if (!name || !target) continue;
    const f = zip.file(normalizePath(target));
    if (!f) continue;
    const doc = parseXml(await f.async('string'));
    out.sheets[name] = parseSheetCells(doc, xfs);
  }
  return out;
}
