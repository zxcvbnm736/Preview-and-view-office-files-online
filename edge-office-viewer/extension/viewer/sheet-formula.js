/* 公式解析与计算，不依赖 DOM。由工作表提供按名称取值和尺寸查询。 */

/* ---------------- 地址工具 ---------------- */
export function colName(c) {
  let s = '';
  c = c + 1;
  while (c > 0) {
    const m = (c - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}
export function colIndex(name) {
  let n = 0;
  for (const ch of name.replace(/\$/g, '').toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/* ---------------- 公式引擎 ---------------- */
export class FErr extends Error {
  constructor(t) { super(t); this.tag = t; }
}
export const ERR = {
  VALUE: '#VALUE!', DIV: '#DIV/0!', REF: '#REF!', NAME: '#NAME?',
  NA: '#N/A', NUM: '#NUM!', CYCLE: '#循环引用!'
};
const MAX_ROW = 1048575, MAX_COL = 16383;

const mkRange = (sheet, r1, c1, r2, c2) => ({ __range: true, sheet: sheet || null, r1, c1, r2, c2 });

/* 子表达式求值（懒加载函数用） */
function evalSrc(src, ctx) {
  const s = String(src == null ? '' : src).trim();
  if (!s) return null;
  return new Parser(s, ctx).parse();
}

/* ===== 值工具 ===== */
function scalar(v) {
  if (v && v.__range) {
    const r = Math.min(v.r1, v.r2), c = Math.min(v.c1, v.c2);
    return v.__ctx ? v.__ctx(r, c, v.sheet) : 0;
  }
  return v;
}
function num(v) {
  const s = scalar(v);
  if (typeof s === 'number') return s;
  if (typeof s === 'boolean') return s ? 1 : 0;
  if (s == null || s === '') return 0;
  const str = String(s).trim();
  const clean = str.replace(/,/g, '');
  // 和 Excel 一致：只有“纯数字”才参与运算，"1L/瓶" * 100 应该是 #VALUE!
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?%?$/.test(clean)) throw new FErr(ERR.VALUE);
  let n = parseFloat(clean.replace('%', ''));
  if (/%$/.test(clean)) n = n / 100;
  if (!isFinite(n)) throw new FErr(ERR.VALUE);
  return n;
}
function rangeMatrix(rg, ctx) {
  const r1 = Math.min(rg.r1, rg.r2), r2 = Math.max(rg.r1, rg.r2);
  const c1 = Math.min(rg.c1, rg.c2), c2 = Math.max(rg.c1, rg.c2);
  const b = (ctx.bounds && ctx.bounds(rg.sheet)) || { maxRow: MAX_ROW, maxCol: MAX_COL };
  const R2 = Math.min(r2, Math.max(b.maxRow, r1));
  const C2 = Math.min(c2, Math.max(b.maxCol, c1));
  if ((R2 - r1 + 1) * (C2 - c1 + 1) > 500000) throw new FErr(ERR.NUM);
  const out = [];
  for (let r = r1; r <= R2; r++) {
    const row = [];
    for (let c = c1; c <= C2; c++) row.push(ctx.get(r, c, rg.sheet));
    out.push(row);
  }
  return out;
}
function rangeValues(rg, ctx) {
  const out = [];
  for (const row of rangeMatrix(rg, ctx)) for (const v of row) out.push(v);
  return out;
}
function flatNums(args, ctx) {
  const out = [];
  const push = (v) => {
    if (v === null || v === '' || typeof v === 'boolean' || v === undefined) return;
    const n = Number(v);
    if (isFinite(n)) out.push(n);
  };
  for (const a of args) {
    if (a && a.__range) { for (const v of rangeValues(a, ctx)) push(v); }
    else push(a);
  }
  return out;
}
// 通配符只用于查找与条件统计。使用逐字符匹配，避免拼接正则。
function matchesPattern(text, pattern) {
  let i = 0, j = 0, star = -1, start = 0;
  while (i < text.length) {
    if (pattern[j] === '*') { star = j++; start = i; }
    else if (pattern[j] === '?' || pattern[j] === text[i]) { i++; j++; }
    else if (star !== -1) { j = star + 1; i = ++start; }
    else return false;
  }
  while (pattern[j] === '*') j++;
  return j === pattern.length;
}

function looseEq(a, b, wildcards = true) {
  if (a == null && b == null) return true;
  if (typeof a === 'number' && typeof b === 'number') return a === b;
  const x = String(a == null ? '' : a).trim();
  const y = String(b == null ? '' : b).trim();
  if (wildcards && typeof b === 'string' && /[*?]/.test(y)) {
    return typeof a === 'string' && matchesPattern(x.toLowerCase(), y.toLowerCase());
  }
  return x.toLowerCase() === y.toLowerCase();
}
function parseCritValue(s) {
  if (s == null) return '';
  const n = Number(String(s).replace(/,/g, ''));
  return (String(s).trim() !== '' && isFinite(n)) ? n : String(s);
}
function matchCriteria(v, crit) {
  let op = '=', target = crit;
  if (typeof crit === 'string') {
    const m = /^(>=|<=|<>|>|<|=)([\s\S]*)$/.exec(crit.trim());
    if (m) { op = m[1]; target = m[2]; }
  }
  const t = parseCritValue(target);
  if (op === '=' || op === '<>') {
    let eq;
    if (target === '') eq = (v == null || v === '');
    else eq = looseEq(v, t);
    return op === '=' ? eq : !eq;
  }
  if (typeof t === 'number' && (v == null || v === '' || !Number.isFinite(Number(v)))) return false;
  const a = Number(v), b = Number(t);
  if (isFinite(a) && isFinite(b) && v !== null && v !== '') {
    if (op === '>') return a > b;
    if (op === '<') return a < b;
    if (op === '>=') return a >= b;
    return a <= b;
  }
  const x = String(v == null ? '' : v), y = String(t);
  if (op === '>') return x > y;
  if (op === '<') return x < y;
  if (op === '>=') return x >= y;
  return x <= y;
}

/* ===== 解析器 ===== */
export class Parser {
  constructor(src, ctx) { this.s = String(src); this.i = 0; this.ctx = ctx; }

  parse() {
    const v = this.comparison();
    this.ws();
    if (this.i < this.s.length) throw new FErr(ERR.VALUE);
    return v;
  }
  ws() { while (this.i < this.s.length && /\s/.test(this.s[this.i])) this.i++; }
  peek() { this.ws(); return this.s[this.i]; }
  takeOp(ops) {
    this.ws();
    for (const op of ops) {
      if (this.s.startsWith(op, this.i)) { this.i += op.length; return op; }
    }
    return null;
  }

  comparison() {
    let a = this.concat();
    for (;;) {
      const op = this.takeOp(['>=', '<=', '<>', '>', '<', '=']);
      if (!op) return a;
      const b = this.concat();
      const x = scalar(a), y = scalar(b);
      switch (op) {
        case '>': a = x > y; break;
        case '<': a = x < y; break;
        case '>=': a = x >= y; break;
        case '<=': a = x <= y; break;
        case '=': a = looseEq(x, y, false); break;
        case '<>': a = !looseEq(x, y, false); break;
      }
    }
  }
  concat() {
    let a = this.additive();
    while (this.peek() === '&') {
      this.i++;
      a = String(scalar(a) ?? '') + String(scalar(this.additive()) ?? '');
      if (a.length > 32767) throw new FErr(ERR.VALUE);
    }
    return a;
  }
  additive() {
    let a = this.multiplicative();
    for (;;) {
      const c = this.peek();
      if (c === '+') { this.i++; a = num(a) + num(this.multiplicative()); }
      else if (c === '-') { this.i++; a = num(a) - num(this.multiplicative()); }
      else return a;
    }
  }
  multiplicative() {
    let a = this.power();
    for (;;) {
      const c = this.peek();
      if (c === '*') { this.i++; a = num(a) * num(this.power()); }
      else if (c === '/') {
        this.i++;
        const d = num(this.power());
        if (d === 0) throw new FErr(ERR.DIV);
        a = num(a) / d;
      } else if (c === '%') { this.i++; a = num(a) / 100; }
      else return a;
    }
  }
  power() {
    const a = this.unary();
    if (this.peek() === '^') { this.i++; return Math.pow(num(a), num(this.power())); }
    return a;
  }
  unary() {
    if (this.peek() === '-') { this.i++; return -num(this.unary()); }
    if (this.peek() === '+') { this.i++; return this.unary(); }
    return this.primary();
  }

  /* 区域对象附带取值器，便于把区域当单值用（=A1、LEN(B2)…） */
  mkRef(sheet, r1, c1, r2, c2) {
    if (Math.min(r1, r2, c1, c2) < 0 || Math.max(r1, r2) > MAX_ROW || Math.max(c1, c2) > MAX_COL) {
      throw new FErr(ERR.REF);
    }
    const rg = mkRange(sheet, r1, c1, r2, c2);
    const ctx = this.ctx;
    rg.__ctx = (r, c, sn) => ctx.get(r, c, sn || rg.sheet || null);
    return rg;
  }

  /* 引用：A1 / A1:B2 / $A$1 / A:C 整列 / 1:3 整行 */
  readRefSpec(sheet) {
    const rest = this.s.slice(this.i);
    let m = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})(?:\s*:\s*(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7}))?/.exec(rest);
    if (m) {
      this.i += m[0].length;
      const r1 = +m[4] - 1, c1 = colIndex(m[2]);
      const r2 = m[8] ? +m[8] - 1 : r1;
      const c2 = m[6] ? colIndex(m[6]) : c1;
      return this.mkRef(sheet, r1, c1, r2, c2);
    }
    m = /^(\$?)([A-Za-z]{1,3})\s*:\s*(\$?)([A-Za-z]{1,3})/.exec(rest);
    if (m) {
      this.i += m[0].length;
      return this.mkRef(sheet, 0, colIndex(m[2]), MAX_ROW, colIndex(m[4]));
    }
    m = /^(\$?)([0-9]{1,7})\s*:\s*(\$?)([0-9]{1,7})/.exec(rest);
    if (m) {
      this.i += m[0].length;
      return this.mkRef(sheet, +m[2] - 1, 0, +m[4] - 1, MAX_COL);
    }
    throw new FErr(ERR.REF);
  }

  primary() {
    const c = this.peek();
    if (c === undefined) throw new FErr(ERR.VALUE);
    if (this.s.startsWith(ERR.REF, this.i)) throw new FErr(ERR.REF);

    if (c === '(') {
      this.i++;
      const v = this.comparison();
      if (this.peek() !== ')') throw new FErr(ERR.VALUE);
      this.i++;
      return v;
    }

    /* '工作表 名'!A1 */
    if (c === "'") {
      const m = /^'((?:[^']|'')+)'!/.exec(this.s.slice(this.i));
      if (m) {
        this.i += m[0].length;
        return this.readRefSpec(m[1].replace(/''/g, "'"));
      }
    }

    if (c === '"' || c === "'") {
      const q = c; this.i++;
      let out = '';
      while (this.i < this.s.length) {
        const ch = this.s[this.i++];
        if (ch !== q) out += ch;
        else if (this.s[this.i] === q) { this.i++; out += q; }
        else return out;
      }
      throw new FErr(ERR.VALUE);
    }

    /* 整行引用 1:3 */
    if (/[0-9.]/.test(c)) {
      const rr = /^(\$?)([0-9]{1,7})\s*:\s*(\$?)([0-9]{1,7})/.exec(this.s.slice(this.i));
      if (rr) {
        this.i += rr[0].length;
        return this.mkRef(null, +rr[2] - 1, 0, +rr[4] - 1, MAX_COL);
      }
      const number = /^(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/i.exec(this.s.slice(this.i));
      if (!number) throw new FErr(ERR.VALUE);
      this.i += number[0].length;
      const n = Number(number[0]);
      if (!isFinite(n)) throw new FErr(ERR.VALUE);
      return n;
    }

    if (/[A-Za-z_$\u4e00-\u9fa5]/.test(c)) {
      /* 先尝试当引用（A1 / A:C），紧跟 '(' 的说明是函数名 */
      if (/[A-Za-z$]/.test(c)) {
        const save = this.i;
        try {
          const ref = this.readRefSpec(null);
          this.ws();
          if (this.s[this.i] === '(' || this.s[this.i] === '!') this.i = save; else return ref;
        } catch (e) { this.i = save; }
      }

      const start = this.i;
      while (this.i < this.s.length && /[A-Za-z0-9_$.\u4e00-\u9fa5]/.test(this.s[this.i])) this.i++;
      const word = this.s.slice(start, this.i);
      this.ws();

      if (this.s[this.i] === '(') { this.i++; return this.func(word.toUpperCase()); }
      if (this.s[this.i] === '!') {           // 跨表引用 数据源!A:C
        this.i++;
        return this.readRefSpec(word.replace(/\$/g, ''));
      }
      if (word.toUpperCase() === 'TRUE') return true;
      if (word.toUpperCase() === 'FALSE') return false;
      throw new FErr(ERR.NAME);
    }

    throw new FErr(ERR.VALUE);
  }

  /* 取出括号内的参数原文（按顶层逗号切分），便于 IF/IFERROR 懒求值 */
  readArgList() {
    const parts = [];
    let depth = 0, cur = '', quote = '';
    for (; this.i < this.s.length; this.i++) {
      const ch = this.s[this.i];
      if (quote) {
        cur += ch;
        if (ch === quote) {
          if (this.s[this.i + 1] === quote) cur += this.s[++this.i];
          else quote = '';
        }
        continue;
      }
      if (ch === '"' || ch === "'") { quote = ch; cur += ch; continue; }
      if (ch === '(') { depth++; cur += ch; continue; }
      if (ch === ')') {
        if (depth === 0) { this.i++; parts.push(cur); return parts; }
        depth--; cur += ch; continue;
      }
      if (ch === ',' && depth === 0) { parts.push(cur); cur = ''; continue; }
      cur += ch;
    }
    throw new FErr(ERR.VALUE);
  }

  func(name) {
    const parts = this.readArgList().map(s => s.trim());
    if (!parts.length) parts.push('');
    return callFn(name, parts, this.ctx);
  }
}

/* 函数名清单（供不支持提示使用） */
export const FUNC_SET = new Set([
  'SUM', 'PRODUCT', 'AVERAGE', 'AVG', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'COUNTBLANK',
  'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'ABS', 'SQRT', 'MOD', 'POWER', 'CEILING', 'FLOOR',
  'IF', 'IFERROR', 'IFNA', 'AND', 'OR', 'NOT', 'ISERROR', 'ISNA', 'ISNUMBER', 'ISTEXT', 'ISBLANK', 'NA',
  'LEN', 'LEFT', 'RIGHT', 'MID', 'UPPER', 'LOWER', 'TRIM', 'CONCAT', 'CONCATENATE', 'TEXT', 'VALUE',
  'VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH',
  'COUNTIF', 'SUMIF', 'AVERAGEIF',
  'TODAY', 'NOW'
]);

function errAsValue(fn) {
  try { return { ok: true, v: fn() }; }
  catch (e) { if (e instanceof FErr) return { ok: false, err: e }; throw e; }
}

function callFn(name, parts, ctx) {
  const ev = (i) => evalSrc(parts[i], ctx);
  // 引用的错误在取值时才产生，必须在 IFERROR 等函数的保护范围内解引用。
  const firstValue = () => errAsValue(() => scalar(ev(0)));

  /* ---- 懒求值：分支不执行就不报错 ---- */
  switch (name) {
    case 'IF': {
      const c = ev(0);
      const t = scalar(c);
      if (t === 0 || t === '' || t === false || t === null) {
        return parts.length > 2 ? ev(2) : false;
      }
      return parts.length > 1 ? ev(1) : true;
    }
    case 'IFERROR':
    case 'IFNA': {
      const r = firstValue();
      if (!r.ok) {
        if (name === 'IFNA' && r.err.tag !== ERR.NA) throw r.err;
        return ev(1);
      }
      return r.v;
    }
    case 'ISERROR': {
      const r = firstValue();
      return !r.ok;
    }
    case 'ISNA': {
      const r = firstValue();
      if (!r.ok) return r.err.tag === ERR.NA;
      return false;
    }
    case 'AND':
    case 'OR': {
      const vals = [];
      for (let i = 0; i < parts.length; i++) {
        const v = ev(i);
        if (v && v.__range) { for (const x of rangeValues(v, ctx)) vals.push(truthy(x)); }
        else vals.push(truthy(v));
      }
      return name === 'AND' ? vals.every(Boolean) : vals.some(Boolean);
    }
    default: break;
  }

  /* ---- 其余函数：先求值所有参数 ---- */
  const args = parts.map((_, i) => ev(i));

  switch (name) {
    /* 统计 */
    case 'SUM': return flatNums(args, ctx).reduce((a, b) => a + b, 0);
    case 'PRODUCT': { const n = flatNums(args, ctx); return n.length ? n.reduce((a, b) => a * b, 1) : 0; }
    case 'AVERAGE': case 'AVG': {
      const n = flatNums(args, ctx);
      if (!n.length) throw new FErr(ERR.DIV);
      return n.reduce((a, b) => a + b, 0) / n.length;
    }
    case 'MIN': { const n = flatNums(args, ctx); return n.length ? n.reduce((a, b) => Math.min(a, b)) : 0; }
    case 'MAX': { const n = flatNums(args, ctx); return n.length ? n.reduce((a, b) => Math.max(a, b)) : 0; }
    case 'COUNT': return flatNums(args, ctx).length;
    case 'COUNTA': {
      let c = 0;
      for (const a of args) {
        if (a && a.__range) { for (const v of rangeValues(a, ctx)) if (v !== null && v !== '') c++; }
        else if (a !== null && a !== '') c++;
      }
      return c;
    }
    case 'COUNTBLANK': {
      let c = 0;
      for (const a of args) {
        if (!a?.__range) throw new FErr(ERR.VALUE);
        // rangeMatrix 为节省资源只读取有效数据区域，区域尾部的空格子仍须计数。
        c += (Math.abs(a.r2 - a.r1) + 1) * (Math.abs(a.c2 - a.c1) + 1);
        for (const v of rangeValues(a, ctx)) if (v != null && v !== '') c--;
      }
      return c;
    }

    /* 数学 */
    case 'ROUND': case 'ROUNDUP': case 'ROUNDDOWN': {
      const v = num(args[0]);
      const p = 10 ** Math.trunc(num(args[1] ?? 0));
      if (!Number.isFinite(p) || !p) throw new FErr(ERR.NUM);
      const round = name === 'ROUND' ? Math.round : name === 'ROUNDUP' ? Math.ceil : Math.floor;
      return Math.sign(v) * round(Number((Math.abs(v) * p).toPrecision(15))) / p;
    }
    case 'INT': return Math.floor(num(args[0]));
    case 'ABS': return Math.abs(num(args[0]));
    case 'SQRT': { const v = num(args[0]); if (v < 0) throw new FErr(ERR.NUM); return Math.sqrt(v); }
    case 'MOD': { const d = num(args[1]); if (d === 0) throw new FErr(ERR.DIV); const x = num(args[0]); return x - d * Math.floor(x / d); }
    case 'POWER': return Math.pow(num(args[0]), num(args[1]));
    case 'CEILING': { const s = num(args[1] || 1); return Math.ceil(num(args[0]) / s) * s; }
    case 'FLOOR': { const s = num(args[1] || 1); return Math.floor(num(args[0]) / s) * s; }

    /* 文本 */
    case 'LEN': return String(scalar(args[0]) ?? '').length;
    case 'LEFT': { const n = args.length > 1 ? num(args[1]) : 1; return String(scalar(args[0]) ?? '').slice(0, Math.max(0, n)); }
    case 'RIGHT': { const n = args.length > 1 ? num(args[1]) : 1; const s = String(scalar(args[0]) ?? ''); return n <= 0 ? '' : s.slice(-n); }
    case 'MID': { const s = String(scalar(args[0]) ?? ''); const st = num(args[1]); const n = num(args[2]); return s.substr(Math.max(0, st - 1), Math.max(0, n)); }
    case 'UPPER': return String(scalar(args[0]) ?? '').toUpperCase();
    case 'LOWER': return String(scalar(args[0]) ?? '').toLowerCase();
    case 'TRIM': return String(scalar(args[0]) ?? '').trim();
    case 'CONCAT': case 'CONCATENATE': {
      let out = '';
      const append = value => {
        if (value == null) return;
        out += String(value);
        if (out.length > 32767) throw new FErr(ERR.VALUE);
      };
      for (const a of args) {
        if (a?.__range) rangeValues(a, ctx).forEach(append);
        else append(a);
      }
      return out;
    }
    case 'TEXT': {
      const v = scalar(args[0]);
      const fmt = String(scalar(args[1]) ?? '');
      if (typeof v === 'number') {
        if (globalThis.XLSX?.SSF) {
          try { return XLSX.SSF.format(fmt, v); } catch { throw new FErr(ERR.VALUE); }
        }
        const dec = Math.min(20, (fmt.match(/\.(0+)/) || [, ''])[1].length);
        if (/[%]/.test(fmt)) return (v * 100).toFixed(dec) + '%';
        if (/#,##/.test(fmt)) return v.toLocaleString('zh-CN', { minimumFractionDigits: dec, maximumFractionDigits: dec });
        return v.toFixed(dec);
      }
      return String(v ?? '');
    }
    case 'VALUE': {
      const n = parseFloat(String(scalar(args[0]) ?? '').replace(/[,\s¥$]/g, ''));
      if (!isFinite(n)) throw new FErr(ERR.VALUE);
      return n;
    }

    /* 逻辑 */
    case 'NOT': return !truthy(args[0]);
    case 'ISNUMBER': { const v = scalar(args[0]); return typeof v === 'number'; }
    case 'ISTEXT': return typeof scalar(args[0]) === 'string';
    case 'ISBLANK': { const v = scalar(args[0]); return v === null || v === ''; }
    case 'NA': throw new FErr(ERR.NA);

    /* 查找 */
    case 'VLOOKUP': {
      const target = scalar(args[0]);
      const table = args[1];
      if (!table || !table.__range) throw new FErr(ERR.VALUE);
      const col = Math.round(num(args[2])) - 1;
      if (col < 0) throw new FErr(ERR.VALUE);
      if (col > Math.abs(table.c2 - table.c1)) throw new FErr(ERR.REF);
      const approx = args.length > 3 ? truthy(args[3]) : true;
      const m = rangeMatrix(table, ctx);
      let best = null;
      for (const row of m) {
        const k = row[0];
        if (k === null || k === undefined || k === '') continue;
        if (looseEq(k, target)) return row[col] === undefined || row[col] === null ? 0 : row[col];
        if (approx && typeof k === 'number' && typeof target === 'number' && k <= target) {
          if (!best || k > best.k) best = { k, row };
        }
      }
      if (approx && best) {
        const v = best.row[col];
        return v === undefined || v === null ? 0 : v;
      }
      throw new FErr(ERR.NA);
    }
    case 'HLOOKUP': {
      const target = scalar(args[0]);
      const table = args[1];
      if (!table || !table.__range) throw new FErr(ERR.VALUE);
      const rowIdx = Math.round(num(args[2])) - 1;
      if (rowIdx < 0) throw new FErr(ERR.VALUE);
      if (rowIdx > Math.abs(table.r2 - table.r1)) throw new FErr(ERR.REF);
      const approx = args.length > 3 ? truthy(args[3]) : true;
      const m = rangeMatrix(table, ctx);
      if (!m.length) throw new FErr(ERR.NA);
      const head = m[0];
      let best = -1;
      for (let c = 0; c < head.length; c++) {
        const k = head[c];
        if (k === null || k === '') continue;
        if (looseEq(k, target)) {
          const v = (m[rowIdx] || [])[c];
          return v === undefined || v === null ? 0 : v;
        }
        if (approx && typeof k === 'number' && typeof target === 'number' && k <= target) best = c;
      }
      if (approx && best >= 0) {
        const v = (m[rowIdx] || [])[best];
        return v === undefined || v === null ? 0 : v;
      }
      throw new FErr(ERR.NA);
    }
    case 'MATCH': {
      const target = scalar(args[0]);
      const arr = args[1];
      if (!arr || !arr.__range) throw new FErr(ERR.VALUE);
      const type = args.length > 2 ? num(args[2]) : 1;
      const vals = rangeValues(arr, ctx);
      let best = -1;
      for (let i = 0; i < vals.length; i++) {
        const v = vals[i];
        if (v === null || v === '') continue;
        if (type === 0) { if (looseEq(v, target)) return i + 1; }
        else if (typeof v === 'number' && typeof target === 'number' && v <= target) best = i;
      }
      if (type !== 0 && best >= 0) return best + 1;
      throw new FErr(ERR.NA);
    }
    case 'INDEX': {
      const arr = args[0];
      if (!arr || !arr.__range) {
        if (Array.isArray(arr)) {
          const i = Math.round(num(args[1])) - 1;
          return arr[i] === undefined ? null : arr[i];
        }
        throw new FErr(ERR.VALUE);
      }
      const m = rangeMatrix(arr, ctx);
      const ri = Math.round(num(args[1])) - 1;
      const ci = parts.length > 2 ? Math.round(num(args[2])) - 1 : 0;
      if (parts.length > 2) {
        const row = m[ri];
        if (!row) throw new FErr(ERR.REF);
        return row[ci] === undefined ? null : row[ci];
      }
      // 单参数：一维区域取第 n 个
      const flat = [];
      for (const row of m) for (const v of row) flat.push(v);
      return flat[ri] === undefined ? null : flat[ri];
    }

    /* 条件统计 */
    case 'COUNTIF': {
      const rg = args[0], crit = scalar(args[1]);
      if (!rg || !rg.__range) throw new FErr(ERR.VALUE);
      const values = rangeValues(rg, ctx);
      const area = (Math.abs(rg.r2 - rg.r1) + 1) * (Math.abs(rg.c2 - rg.c1) + 1);
      let c = matchCriteria(null, crit) ? area - values.length : 0;
      for (const v of values) if (matchCriteria(v, crit)) c++;
      return c;
    }
    case 'SUMIF': {
      const rg = args[0], crit = scalar(args[1]);
      if (!rg || !rg.__range) throw new FErr(ERR.VALUE);
      const sumRg = args.length > 2 ? args[2] : null;
      const basis = rangeMatrix(rg, ctx);
      const sums = sumRg && sumRg.__range ? rangeMatrix(sumRg, ctx) : basis;
      let total = 0;
      for (let r = 0; r < basis.length; r++) {
        for (let c = 0; c < basis[r].length; c++) {
          if (matchCriteria(basis[r][c], crit)) {
            const v = (sums[r] || [])[c];
            const n = Number(v);
            if (isFinite(n)) total += n;
          }
        }
      }
      return total;
    }
    case 'AVERAGEIF': {
      const rg = args[0], crit = scalar(args[1]);
      if (!rg || !rg.__range) throw new FErr(ERR.VALUE);
      const basis = rangeMatrix(rg, ctx);
      const sums = args.length > 2 && args[2] && args[2].__range ? rangeMatrix(args[2], ctx) : basis;
      let total = 0, n = 0;
      for (let r = 0; r < basis.length; r++) {
        for (let c = 0; c < basis[r].length; c++) {
          if (matchCriteria(basis[r][c], crit)) {
            const v = (sums[r] || [])[c];
            if (typeof v === 'number' && Number.isFinite(v)) { total += v; n++; }
          }
        }
      }
      if (!n) throw new FErr(ERR.DIV);
      return total / n;
    }

    /* 日期 */
    case 'TODAY': {
      const d = new Date();
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
    }
    case 'NOW': return new Date().toLocaleString('zh-CN');
    default: throw new FErr(ERR.NAME);
  }
}

function truthy(v) {
  const s = scalar(v);
  if (typeof s === 'number') return s !== 0;
  if (typeof s === 'boolean') return s;
  if (s == null || s === '') return false;
  if (typeof s === 'string') return !/^(false|0|)$/i.test(s.trim());
  return !!s;
}


// 内部 A1 引用随结构编辑移动。保留文本常量、外部工作簿、结构化引用和函数名。
const REFERENCE = /"(?:[^"]|"")*"|(?<![\w.\u4e00-\u9fff!])((?:'(?:[^']|'')+'|[\w.\u4e00-\u9fff]+)!)?(\$?[a-z]{1,3}\$?\d{1,7}(?:\s*:\s*\$?[a-z]{1,3}\$?\d{1,7})?|\$?[a-z]{1,3}\s*:\s*\$?[a-z]{1,3}|\$?\d{1,7}\s*:\s*\$?\d{1,7})(?![\w.\u4e00-\u9fff!]|\s*\()/gi;

export function shiftReferences(formula, { owner, target, axis = 'r', at, n, insert, rowOffset }) {
  if (formula.includes('[')) return formula;
  const sorting = rowOffset !== undefined;
  const isRow = axis === 'r';
  const component = isRow ? /(\$?)(\d+)$/ : /^(\$?)([A-Za-z]+)/;
  return formula.replace(REFERENCE, (text, prefix, address) => {
    if (!address) return text;
    const sheet = prefix ? prefix.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'") : owner;
    if (!sorting && sheet.toLowerCase() !== target.toLowerCase()) return text;
    const endpoints = address.split(/\s*:\s*/);
    const parsed = endpoints.map(s => component.exec(s));
    if (parsed.some(x => !x)) return text;
    const positions = parsed.map(([, , token]) => isRow ? Number(token) - 1 : colIndex(token));
    const low = Math.min(...positions), high = Math.max(...positions);
    if (!sorting && !insert && low >= at && high < at + n) return ERR.REF;
    const next = positions.map((p, i) => {
      if (sorting) return parsed[i][1] ? p : p + rowOffset;
      if (p < at) return p;
      if (insert) return p + n;
      if (p >= at + n) return p - n;
      return p === low ? at : at - 1;
    });
    if (next.some(p => p < 0 || p > (isRow ? MAX_ROW : MAX_COL))) return ERR.REF;
    const shifted = endpoints.map((value, i) => value.replace(component, (_, absolute) =>
      absolute + (isRow ? String(next[i] + 1) : colName(next[i]))));
    return (prefix || '') + shifted.join(':');
  });
}
