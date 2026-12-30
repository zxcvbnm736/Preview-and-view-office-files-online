/* Excel 表格编辑器（.xlsx / .xls / .csv 预览 / 编辑 / 导出） */

import { $, $$, toast, readAsArrayBuffer, downloadBlob, safeName, baseName, copyText } from './common.js';
import { borderCss } from './xlsx-style.js';
import { Parser, FErr, ERR, FUNC_SET, colName, shiftReferences } from './sheet-formula.js';
import { ROWS, COLS, gridSize, newSheet, parseValue, parseDelimited, quoteField, readWorkbook, writeWorkbook } from './sheet-data.js';

export { colName, colIndex, FUNC_SET } from './sheet-formula.js';

/* ---------------- 数字格式 ---------------- */
function formatValue(v, st, date1904) {
  if (v === null || v === undefined || v === '') return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  const fmt = st && st.fmt;
  const dec = st && st.dec != null ? st.dec : null;
  if (typeof v === 'number') {
    if (!isFinite(v)) return '#REF!';
    if (st?.formatCode) {
      try { return XLSX.SSF.format(st.formatCode, v, { date1904 }); }
      catch { /* 不能解析的自定义格式继续走常规格式 */ }
    }
    switch (fmt) {
      case 'percent': {
        const d = dec != null ? dec : 2;
        return (v * 100).toFixed(d) + '%';
      }
      case 'currency': {
        const d = dec != null ? dec : 2;
        return (st.sym || '¥') + v.toLocaleString('zh-CN', { minimumFractionDigits: d, maximumFractionDigits: d });
      }
      case 'number': {
        const d = dec != null ? dec : 2;
        return v.toLocaleString('zh-CN', { minimumFractionDigits: d, maximumFractionDigits: d });
      }
      case 'thousand': {
        const d = dec != null ? dec : 0;
        return v.toLocaleString('zh-CN', { minimumFractionDigits: d, maximumFractionDigits: d });
      }
      default: return Number.isInteger(v) ? String(v) : String(Number(v.toPrecision(15)));
    }
  }
  return String(v);
}

/* ---------------- 编辑器 ---------------- */
export class SheetEditor {
  constructor(app) {
    this.app = app;
    this.kind = 'sheet';
    this.name = '未命名表格';
    this.dirty = false;
    this.zoom = 1;
    this.sheets = [newSheet('Sheet1')];
    this.date1904 = false;
    this.revision = 0;
    this.pageStart = 0;
    this.disposed = false;
    this.active = 0;
    this.sel = { r: 0, c: 0, r2: 0, c2: 0 };
    this.showGrid = true;
    this.showFormula = false;
    this.freezeTop = false;
    this.cellEls = new Map();
    this._cache = new Map();
  }

  get sheet() { return this.sheets[this.active]; }

  /* --------- 挂载 --------- */
  mount() {
    const stage = this.app.stage;
    stage.className = 'stage';
    stage.innerHTML = `
      <div class="sheet-wrap">
        <div class="sheet-top">
          <div class="name-box" id="nameBox">A1</div>
          <div class="fx-btn" id="fxBtn" title="插入函数">fx</div>
          <input class="fx-input" id="fxInput" spellcheck="false" placeholder="输入内容，或以 = 开头输入公式" />
        </div>
        <div class="grid-scroll" id="gridScroll"><table class="grid" id="gridTable"><tbody id="gridBody"></tbody></table></div>
        <div class="sheet-tabs" id="sheetTabs"></div>
      </div>`;

    this.scroll = $('#gridScroll', stage);
    this.table = $('#gridTable', stage);
    this.tbody = $('#gridBody', stage);
    this.fxInput = $('#fxInput', stage);
    this.nameBox = $('#nameBox', stage);

    // 浏览器菜单及 Ctrl+P 也会触发这两个事件，为没有经过「另存为」的打印添加范围说明。
    this.beforePrint = () => {
      if (!this.table.isConnected) return;
      this.flushEdits();
      if (this.rowCount() <= this.pageSize()) return;
      const caption = this.table.createCaption();
      caption.style.cssText = 'text-align:left;padding:6px;font-weight:600';
      caption.textContent = this.sheet.name + ' · ' + this.printRange();
    };
    this.afterPrint = () => this.table.deleteCaption();
    window.addEventListener('beforeprint', this.beforePrint);
    window.addEventListener('afterprint', this.afterPrint);

    this.tbody.addEventListener('mousedown', (e) => this.onCellMouseDown(e));
    this.tbody.addEventListener('dblclick', (e) => {
      const td = e.target.closest('td.cell');
      if (!td) return;
      const r = +td.dataset.r, c = +td.dataset.c;
      this.sel = { r, c, r2: r, c2: c };
      this.applySelClasses();
      this.startEdit(this.currentText());
    });
    this.scroll.addEventListener('keydown', (e) => this.onKeyDown(e));
    this.scroll.tabIndex = 0;

    this.fxInput.addEventListener('input', () => { this.pendingFormula = true; });
    this.fxInput.addEventListener('blur', () => this.commitFx());
    this.fxInput.addEventListener('keydown', (e) => {
      if (e.isComposing || e.keyCode === 229) return;
      if (e.key === 'Enter') { this.commitFx(); this.scroll.focus(); e.preventDefault(); }
      if (e.key === 'Escape') { this.syncFx(); this.scroll.focus(); }
    });
    $('#fxBtn', stage).onclick = () => { this.fxInput.focus(); this.fxInput.value = '='; };
    this.scroll.addEventListener('paste', e => {
      if (this.editing || !e.clipboardData) return;
      e.preventDefault();
      this.pasteTsv(e.clipboardData.getData('text/plain'));
    });

    this.renderTabs();
    this.render();
  }

  destroy() {
    this.disposed = true;
    window.removeEventListener('beforeprint', this.beforePrint);
    window.removeEventListener('afterprint', this.afterPrint);
    this.cellEls.clear();
    this._cache.clear();
  }

  flushEdits() {
    this.commitEdit(true);
    this.commitFx();
  }

  /* --------- 载入 --------- */
  async load(file, name) {
    this.name = name || file.name;
    const result = await readWorkbook(await readAsArrayBuffer(file), this.name, file.type);
    if (this.disposed) return;
    this.sheets = result.sheets;
    this.date1904 = result.date1904;
    this.dirty = false;
    this.switchSheet(0);
    this.warnUnsupportedFuncs();
    if (result.warnings.length) toast(result.warnings.join(' '), 'warn', 7000);
  }

  /* 载入后提示：哪些函数引擎还不认识（避免一片 #NAME? 却不知道原因） */
  warnUnsupportedFuncs() {
    const unknown = new Set();
    this.sheets.forEach(sh => {
      (sh.cells || []).forEach(row => {
        if (!row) return;
        row.forEach(cell => {
          if (!cell || !cell.f) return;
          const re = /([A-Za-z][A-Za-z0-9._]*)\s*\(/g;
          let m;
          while ((m = re.exec(cell.f))) {
            const n = m[1].toUpperCase();
            if (!FUNC_SET.has(n)) unknown.add(n);
          }
        });
      });
    });
    if (unknown.size) {
      const list = Array.from(unknown);
      toast(`有 ${list.length} 个函数暂不支持：${list.slice(0, 5).join('、')}${list.length > 5 ? '…' : ''}，相关单元格会显示 #NAME?`, 'warn', 7000);
      return list;
    }
    return [];
  }

  /* --------- 尺寸 --------- */
  dataRows() { return this.sheet.cells.length; }
  dataCols() { return gridSize(this.sheet).cols; }
  rowCount() { return Math.min(ROWS, Math.max(60, gridSize(this.sheet).rows + 30)); }
  colCount() { return Math.min(COLS, Math.max(26, this.dataCols() + 4)); }

  // 以可见列数决定分段长度，避免滚动到底部时重复创建几十万个 DOM 节点。
  pageSize() { return Math.min(500, Math.floor(30000 / this.colCount())); }

  gotoRow(r) {
    const n = this.pageSize();
    const start = Math.floor(r / n) * n;
    if (start !== this.pageStart) {
      this.pageStart = start;
      this.render();
    } else this.applySelClasses();
    this.scrollIntoView(r, this.sel.c2);
  }

  getCell(r, c) {
    const row = this.sheet.cells[r];
    return row && row[c] ? row[c] : null;
  }
  ensureCell(r, c) {
    if (r < 0 || r >= ROWS || c < 0 || c >= COLS) throw new Error('单元格超出编辑范围');
    const row = this.sheet.cells[r] ??= [];
    if (!row[c]) row[c] = {};
    return row[c];
  }

  /* --------- 求值 --------- */
  resolveSheet(name) {
    if (!name || name === this.sheet.name) return this.sheet;
    const key = String(name).trim().toLowerCase();
    const found = this.sheets.find(x => String(x.name).trim().toLowerCase() === key);
    return found || null;
  }

  boundsOf(sheetName) {
    const s = this.resolveSheet(sheetName) || this.sheet;
    const cells = s.cells || [];
    let maxCol = 0;
    for (const row of cells) if (row && row.length - 1 > maxCol) maxCol = row.length - 1;
    return { maxRow: Math.max(0, cells.length - 1), maxCol };
  }

  /* 支持跨表：sheetName 为空表示当前表 */
  valueOf(r, c, stack, sheetName) {
    stack = stack || new Set();
    const sheet = this.resolveSheet(sheetName);
    if (!sheet) throw new FErr(ERR.REF);
    const skey = sheet.name;
    const ck = skey + '!' + r + ',' + c;

    if (stack.has(ck)) throw new FErr(ERR.CYCLE);
    if (stack.size > 256) throw new FErr(ERR.NUM);
    if (this._cache.has(ck)) return this._cache.get(ck);

    const row = sheet.cells[r];
    const cell = row && row[c] ? row[c] : null;
    let out;
    if (!cell) {
      out = null;
    } else if (cell.f) {
      stack.add(ck);
      try {
        const p = new Parser(cell.f, {
          get: (rr, cc, sn) => this.valueOf(rr, cc, stack, sn || skey),
          bounds: (sn) => this.boundsOf(sn || skey)
        });
        const v = p.parse();
        out = (v && v.__range)
          ? this.valueOf(Math.min(v.r1, v.r2), Math.min(v.c1, v.c2), stack, v.sheet || skey)
          : v;
        if (typeof out === 'number' && !Number.isFinite(out)) throw new FErr(ERR.NUM);
        if (typeof out === 'string' && out.length > 32767) throw new FErr(ERR.VALUE);
      } finally {
        stack.delete(ck);
      }
    } else {
      if (cell.error) throw new FErr(cell.error);
      out = cell.v === undefined ? null : cell.v;
    }

    if (cell?.f) this._cache.set(ck, out);
    return out;
  }

  cellDisplay(r, c) {
    const cell = this.getCell(r, c);
    if (!cell) return { text: '', num: false };
    if (cell.f) {
      try {
        const v = this.valueOf(r, c);
        return { text: formatValue(v, cell.s, this.date1904), num: typeof v === 'number' };
      } catch (e) {
        return { text: e.tag || '#错误', num: false };
      }
    }
    if (cell.error) return { text: cell.error, num: false };
    return { text: formatValue(cell.v, cell.s, this.date1904), num: typeof cell.v === 'number' };
  }

  displayOf(r, c) { return this.cellDisplay(r, c).text; }

  /* --------- 渲染 --------- */
  render() {
    if (this._cache) this._cache.clear();
    const cols = this.colCount();
    const s = this.sheet;
    const pageSize = this.pageSize();
    const total = this.rowCount();
    this.pageStart = Math.floor(Math.min(total - 1, this.pageStart) / pageSize) * pageSize;
    const rows = Math.min(total, this.pageStart + pageSize);
    this.renderPager(rows, total);
    const mergeMap = new Map();
    for (const m of s.merges) {
      if (m.r >= rows || m.r + m.rs <= this.pageStart) continue;
      const first = Math.max(this.pageStart, m.r);
      const end = Math.min(rows, m.r + m.rs);
      for (let r = first; r < end; r++) {
        for (let c = m.c; c < Math.min(cols, m.c + m.cs); c++) {
          mergeMap.set(r + ',' + c, { covered: true });
        }
      }
      mergeMap.set(first + ',' + m.c, { ...m, rs: end - first });
    }

    let head = '<tr><th class="gh corner" style="width:44px;min-width:44px"></th>';
    for (let c = 0; c < cols; c++) {
      const w = s.cols[c] || 88;
      head += `<th class="gh" data-c="${c}" style="width:${w}px;min-width:${w}px">${colName(c)}</th>`;
    }
    head += '</tr>';

    let body = '';
    for (let r = this.pageStart; r < rows; r++) {
      let maxFs = 0;
      for (let c = 0; c < cols; c++) {
        const cc = this.getCell(r, c);
        if (cc && cc.s && cc.s.fs && cc.s.fs > maxFs) maxFs = cc.s.fs;
      }
      const rowH = maxFs > 13 ? Math.max(24, Math.round(maxFs * 1.45)) : 24;
      body += `<tr style="height:${rowH}px"><th class="rh" data-r="${r}">${r + 1}</th>`;
      for (let c = 0; c < cols; c++) {
        const mm = mergeMap.get(r + ',' + c);
        if (mm && mm.covered) continue;
        const cell = this.getCell(mm ? mm.r : r, c);
        const w = s.cols[c] || 88;
        let span = '';
        let W = w;
        if (mm && !mm.covered) {
          if (mm.rs > 1) span += ` rowspan="${mm.rs}"`;
          if (mm.cs > 1) { span += ` colspan="${mm.cs}"`; W = 0; for (let k = 0; k < mm.cs; k++) W += s.cols[c + k] || 88; }
        }
        const st = (cell && cell.s) || {};
        let style = `width:${w}px;min-width:${w}px;`;
        if (st.bg) style += `background:${st.bg};`;
        if (st.color) style += `color:${st.color};`;
        if (st.b) style += 'font-weight:700;';
        if (st.i) style += 'font-style:italic;';
        {
          const deco = [];
          if (st.u) deco.push('underline');
          if (st.st) deco.push('line-through');
          if (deco.length) style += `text-decoration:${deco.join(' ')};`;
        }
        if (st.fs) style += `font-size:${st.fs}px;`;
        if (st.bd) style += borderCss(st.bd);
        const info = this.cellDisplay(mm ? mm.r : r, c);
        if (st.al === 'center') style += 'text-align:center;';
        else if (st.al === 'right') style += 'text-align:right;';
        else if (st.al === 'left') style += 'text-align:left;';
        else if (info.num) style += 'text-align:right;';   // 和 Excel 一样：数字默认右对齐
        if (rowH > 24) style += `height:${rowH}px;line-height:${rowH - 2}px;`;
        if (W !== w) style = style.replace(`width:${w}px;min-width:${w}px;`, `width:${W}px;min-width:${W}px;`);
        const txt = this.showFormula && cell && cell.f ? '=' + cell.f : info.text;
        body += `<td class="cell${st.wrap ? ' wrap' : ''}" data-r="${mm ? mm.r : r}" data-c="${c}"${span} style="${style}">${escapeText(txt)}</td>`;
      }
      body += '</tr>';
    }

    this.tbody.innerHTML = head + body;
    this.cellEls = new Map();
    $$('td.cell', this.tbody).forEach(td => this.cellEls.set(td.dataset.r + ',' + td.dataset.c, td));
    this.applySelClasses();
  }

  applySelClasses() {
    if (!this.cellEls) return;
    $$('.sel', this.tbody).forEach(el => el.classList.remove('sel'));
    $$('.active', this.tbody).forEach(el => el.classList.remove('active'));

    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    for (let r = Math.max(r1, this.pageStart); r <= Math.min(r2, this.pageStart + this.pageSize() - 1); r++) {
      for (let c = c1; c <= c2; c++) {
        const el = this.cellEls.get(r + ',' + c);
        if (el) el.classList.add('sel');
      }
    }
    const a = this.cellEls.get(this.sel.r + ',' + this.sel.c);
    if (a) a.classList.add('active');
    for (let c = c1; c <= c2; c++) {
      const h = this.tbody.querySelector(`.gh[data-c="${c}"]`);
      if (h) h.classList.add('sel');
    }
    for (let r = Math.max(this.pageStart, r1); r <= Math.min(r2, this.pageStart + this.pageSize() - 1); r++) {
      const h = this.tbody.querySelector(`.rh[data-r="${r}"]`);
      if (h) h.classList.add('sel');
    }
    this.nameBox.textContent = this.selRangeName();
    this.syncFx();
    this.app.refreshStatus();
    this.app.refreshRibbonState();
  }

  selRangeName() {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    const a = colName(c1) + (r1 + 1);
    return (r1 === r2 && c1 === c2) ? a : a + ':' + colName(c2) + (r2 + 1);
  }

  syncFx() {
    this.pendingFormula = false;
    this.fxInput.value = this.currentText();
  }

  commitFx() {
    if (!this.pendingFormula) return;
    this.pendingFormula = false;
    if (this.fxInput.value !== this.currentText()) this.setCellValue(this.sel.r, this.sel.c, this.fxInput.value);
  }

  /* --------- 交互 --------- */
  onCellMouseDown(e) {
    const td = e.target.closest('td.cell');
    const rh = e.target.closest('th.rh');
    const gh = e.target.closest('th.gh:not(.corner)');
    this.flushEdits();
    if (td) {
      e.preventDefault();
      const r = +td.dataset.r, c = +td.dataset.c;
      if (e.shiftKey) { this.sel.r2 = r; this.sel.c2 = c; }
      else this.sel = { r, c, r2: r, c2: c };
      this.applySelClasses();
      this.scroll.focus();
    } else if (rh) {
      const r = +rh.dataset.r;
      this.sel = { r, c: 0, r2: r, c2: this.colCount() - 1 };
      this.applySelClasses();
    } else if (gh) {
      const c = +gh.dataset.c;
      this.sel = { r: 0, c, r2: this.rowCount() - 1, c2: c };
      this.applySelClasses();
    }
  }

  onKeyDown(e) {
    if (this.editing || e.isComposing || e.keyCode === 229) return;
    const { r, c } = this.sel;
    const shift = e.shiftKey && e.key !== 'Tab';
    const move = (dr, dc) => {
      const nr = Math.max(0, Math.min(this.rowCount() - 1, (shift ? this.sel.r2 : r) + dr));
      const nc = Math.max(0, Math.min(this.colCount() - 1, (shift ? this.sel.c2 : c) + dc));
      if (shift) { this.sel.r2 = nr; this.sel.c2 = nc; }
      else this.sel = { r: nr, c: nc, r2: nr, c2: nc };
      this.gotoRow(nr);
    };

    switch (e.key) {
      case 'ArrowUp': e.preventDefault(); move(-1, 0); return;
      case 'ArrowDown': e.preventDefault(); move(1, 0); return;
      case 'ArrowLeft': e.preventDefault(); move(0, -1); return;
      case 'ArrowRight': e.preventDefault(); move(0, 1); return;
      case 'Tab': e.preventDefault(); move(0, e.shiftKey ? -1 : 1); return;
      case 'Enter': e.preventDefault(); this.startEdit(this.currentText()); return;
      case 'F2': e.preventDefault(); this.startEdit(this.currentText()); return;
      case 'Delete':
      case 'Backspace': e.preventDefault(); this.clearSelection(); return;
      case 'Home': e.preventDefault(); this.sel = { r, c: 0, r2: r, c2: 0 }; this.applySelClasses(); return;
      default: break;
    }
    if ((e.ctrlKey || e.metaKey) && ['c', 'x', 'v', 'a'].includes(e.key.toLowerCase())) {
      this.handleClipboard(e);
      return;
    }
    if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      this.startEdit(e.key);
    }
  }

  handleClipboard(e) {
    const k = e.key.toLowerCase();
    if (k === 'c' || k === 'x') {
      e.preventDefault();
      this.copySelection(k === 'x');
    } else if (k === 'a') {
      e.preventDefault();
      this.sel = { r: 0, c: 0, r2: Math.max(0, this.dataRows() - 1), c2: Math.max(0, this.dataCols() - 1) };
      this.applySelClasses();
    }
    // Ctrl+V 交给原生 paste 事件，不要求额外剪贴板读取权限。
  }

  async copySelection(cut) {
    const sheet = this.sheet, revision = this.revision, range = this.selRangeName();
    try {
      if (!await copyText(this.selectionTsv())) throw new Error();
    } catch {
      toast('无法写入剪贴板，单元格内容已保留。', 'warn');
      return;
    }
    if (this.disposed) return;
    if (cut && sheet === this.sheet && revision === this.revision && range === this.selRangeName()) {
      this.clearSelection();
      toast('已剪切', 'ok');
    } else toast(cut ? '选区已变化，仅复制内容' : '已复制', 'ok');
  }

  selectionTsv() {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    const lines = [];
    for (let r = r1; r <= r2; r++) {
      const row = [];
      for (let c = c1; c <= c2; c++) {
        const cell = this.getCell(r, c);
        row.push(quoteField(cell?.f ? '=' + cell.f : cell?.error ?? cell?.v, '\t'));
      }
      lines.push(row.join('\t'));
    }
    return lines.join('\n');
  }

  pasteTsv(txt) {
    if (!txt || this.disposed) return;
    let rows;
    try { rows = parseDelimited(String(txt), '\t', this.sel.r, this.sel.c); }
    catch (e) { toast('未粘贴。' + e.message, 'warn', 5000); return; }
    rows.forEach((row, i) => row.forEach((v, j) => {
      this.setCellValue(this.sel.r + i, this.sel.c + j, v, true);
    }));
    this.render();
    this.markDirty();
    toast('已粘贴', 'ok');
  }

  clearSelection() {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const cell = this.getCell(r, c);
        if (cell) {
          delete cell.v; delete cell.f; delete cell.error;
          if (!cell.s) this.sheet.cells[r][c] = null;
        }
      }
    }
    this.render();
    this.markDirty();
  }

  currentText() {
    const cell = this.getCell(this.sel.r, this.sel.c);
    if (!cell) return '';
    return cell.f ? '=' + cell.f : cell.error ?? String(cell.v ?? '');
  }

  setCellValue(r, c, raw, silent) {
    const txt = raw == null ? '' : String(raw);
    const current = this.getCell(r, c);
    if (!txt && !current) return;
    const cell = current || this.ensureCell(r, c);
    delete cell.error;
    delete cell.f;
    delete cell.v;
    if (txt.startsWith('=') && txt.length > 1) cell.f = txt.slice(1);
    else if (txt) cell.v = parseValue(txt);
    else if (!cell.s) this.sheet.cells[r][c] = null;
    this._cache.clear();
    if (!silent) {
      this.render();
      this.markDirty();
    }
  }

  startEdit(initial) {
    if (this.editing) return;
    const r = this.sel.r, c = this.sel.c;
    const td = this.cellEls.get(r + ',' + c);
    if (!td) return;
    const ta = document.createElement('textarea');
    ta.className = 'cell-edit';
    ta.value = initial == null ? '' : initial;
    const box = td.getBoundingClientRect(), scrollBox = this.scroll.getBoundingClientRect();
    ta.style.left = (box.left - scrollBox.left + this.scroll.scrollLeft) + 'px';
    ta.style.top = (box.top - scrollBox.top + this.scroll.scrollTop) + 'px';
    ta.style.width = Math.max(box.width, 80) + 'px';
    ta.style.height = Math.max(25, box.height + 2) + 'px';
    this.scroll.appendChild(ta);
    ta.focus();
    const end = ta.value.length;
    try { ta.setSelectionRange(end, end); } catch (e) {}
    this.editing = true;
    this.editEl = ta;

    ta.addEventListener('keydown', (e) => {
      if (e.isComposing || e.keyCode === 229) { e.stopPropagation(); return; }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { this.commitEdit(true); return; }
      if (e.key === 'Enter') { e.preventDefault(); this.commitEdit(); this.moveSel(1, 0); }
      else if (e.key === 'Tab') { e.preventDefault(); this.commitEdit(); this.moveSel(0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Escape') { e.preventDefault(); this.cancelEdit(); }
      e.stopPropagation();
    });
    ta.addEventListener('blur', () => { if (this.editing) this.commitEdit(true); });
  }

  commitEdit(silentMove) {
    if (!this.editing) return;
    const ta = this.editEl;
    const val = ta.value;
    this.editing = false;
    this.editEl = null;
    ta.remove();
    if (val !== this.currentText()) this.setCellValue(this.sel.r, this.sel.c, val);
    if (!silentMove) this.scroll.focus();
  }

  cancelEdit() {
    if (!this.editing) return;
    this.editing = false;
    this.editEl.remove();
    this.editEl = null;
    this.scroll.focus();
  }

  moveSel(dr, dc) {
    const nr = Math.max(0, Math.min(this.rowCount() - 1, this.sel.r + dr));
    const nc = Math.max(0, Math.min(this.colCount() - 1, this.sel.c + dc));
    this.sel = { r: nr, c: nc, r2: nr, c2: nc };
    this.gotoRow(nr);
    this.scroll.focus();
  }

  scrollIntoView(r, c) {
    const td = this.cellEls.get(r + ',' + c);
    if (!td) return;
    const box = td.getBoundingClientRect(), frame = this.scroll.getBoundingClientRect();
    if (box.top < frame.top + 24 * this.zoom) this.scroll.scrollTop += box.top - frame.top - 26 * this.zoom;
    else if (box.bottom > frame.top + this.scroll.clientHeight) this.scroll.scrollTop += box.bottom - frame.top - this.scroll.clientHeight;
    if (box.left < frame.left + 44 * this.zoom) this.scroll.scrollLeft += box.left - frame.left - 46 * this.zoom;
    else if (box.right > frame.left + this.scroll.clientWidth) this.scroll.scrollLeft += box.right - frame.left - this.scroll.clientWidth;
  }

  markDirty() { this.revision++; this.dirty = true; this.app.setDirty(true); }

  /* --------- 工作表 --------- */
  switchSheet(index) {
    if (!this.sheets[index]) return;
    this.flushEdits();
    this.active = index;
    this.sel = { r: 0, c: 0, r2: 0, c2: 0 };
    this.pageStart = 0;
    this.scroll.scrollTop = this.scroll.scrollLeft = 0;
    this.renderTabs();
    this.render();
    this.app.renderSide();
  }

  renderPager(end, total) {
    const box = $('#sheetTabs', this.app.stage);
    if (!box) return;
    box.querySelector('.sheet-pager')?.remove();
    if (this.pageSize() >= total) return;
    const bar = document.createElement('div');
    bar.className = 'sheet-pager';
    bar.style.cssText = 'display:flex;align-items:center;flex:none;gap:4px;padding:0 6px;color:var(--text-2)';
    bar.innerHTML = `<button class="st-tab" type="button" title="上一段" ${this.pageStart === 0 ? 'disabled' : ''}>上页</button>
      <span>${this.pageStart + 1}–${end} / ${total} 行</span>
      <button class="st-tab" type="button" title="下一段" ${end >= total ? 'disabled' : ''}>下页</button>`;
    const go = r => {
      this.flushEdits();
      this.sel = { r, c: 0, r2: r, c2: 0 };
      this.gotoRow(r);
      this.scroll.scrollTop = this.scroll.scrollLeft = 0;
      this.scroll.focus();
    };
    bar.firstElementChild.onclick = () => go(Math.max(0, this.pageStart - this.pageSize()));
    bar.lastElementChild.onclick = () => go(end);
    box.prepend(bar);
  }

  renderTabs() {
    const box = $('#sheetTabs', this.app.stage);
    if (!box) return;
    box.innerHTML = this.sheets.map((s, i) =>
      `<div class="st-tab ${i === this.active ? 'active' : ''}" data-i="${i}">${escapeText(s.name)}</div>`
    ).join('') + `<button class="st-add" id="stAdd" title="新建工作表">+</button>`;
    $$('.st-tab', box).forEach(t => {
      t.onclick = () => this.switchSheet(+t.dataset.i);
      t.oncontextmenu = (e) => {
        e.preventDefault();
        this.app.showSheetMenu(e, +t.dataset.i);
      };
    });
    const add = $('#stAdd', box);
    if (add) add.onclick = () => this.exec('add-sheet');
  }

  /* --------- 功能区 --------- */
  ribbon() {
    const cur = this.getCell(this.sel.r, this.sel.c);
    const st = (cur && cur.s) || {};
    const lg = (id, ic, label, opt = {}) => ({ id, icon: ic, label, size: 'lg', ...opt });
    const sm = (id, ic, label, opt = {}) => ({ id, icon: ic, label, size: 'sm', ...opt });

    const home = [
      { label: '剪贴板', items: [
        lg('paste', 'paste', '粘贴'),
        { col: [sm('cut', 'cut', '剪切'), sm('copy', 'copy', '复制')] }
      ]},
      { label: '字体', items: [
        { combo: `<select class="rb-select" id="shSize" title="字号" style="width:70px">${[10, 11, 12, 14, 16, 18, 20, 24].map(v => `<option ${v === (st.fs || 12) ? 'selected' : ''}>${v}</option>`).join('')}</select>` },
        { col: [
          [sm('bold', 'bold', 'B', { active: !!st.b }), sm('italic', 'italic', 'I', { active: !!st.i }), sm('underline', 'underline', 'U', { active: !!st.u })],
          [sm('color', 'fontcolor', '字色', { picker: 'fore' }), sm('fill', 'fill', '填充', { picker: 'back' })]
        ]},
      ]},
      { label: '对齐', items: [
        { col: [
          [sm('al-left', 'al-left', '', { active: st.al === 'left' }), sm('al-center', 'al-center', '', { active: st.al === 'center' }), sm('al-right', 'al-right', '', { active: st.al === 'right' })],
          [sm('wrap', 'al-justify', '换行', { active: !!st.wrap }), sm('merge', 'merge', '合并居中')]
        ]},
      ]},
      { label: '数字', items: [
        { col: [
          [sm('fmt-general', 'clear', '常规'), sm('fmt-number', 'function', '数值')],
          [sm('fmt-percent', 'percent', '百分比'), sm('fmt-currency', 'currency', '货币')]
        ]},
      ]},
      { label: '单元格', items: [
        { col: [
          [sm('insert-row', 'rows', '插入行'), sm('insert-col', 'cols', '插入列'),
           sm('delete-row', 'rows', '删除行'), sm('delete-col', 'cols', '删除列')],
          [sm('clear', 'clear', '清除内容'), sm('sort-asc', 'sort', '升序'), sm('sort-desc', 'sort', '降序')]
        ]},
      ]},
    ];

    const insert = [
      { label: '表格', items: [
        lg('add-sheet', 'sheet', '新建工作表'),
        lg('insert-row', 'rows', '插入行'),
        lg('insert-col', 'cols', '插入列'),
      ]},
      { label: '数据', items: [
        lg('sort-asc', 'sort', '升序排序'),
        lg('sort-desc', 'sort', '降序排序'),
        lg('clear', 'clear', '清除内容'),
      ]},
    ];

    const formula = [
      { label: '函数库', items: [
        lg('autosum', 'sum', '自动求和'),
        lg('f-sum', 'function', 'SUM'),
        lg('f-avg', 'function', 'AVERAGE'),
      ]},
      { label: ' ', items: [
        lg('f-max', 'function', 'MAX'),
        lg('f-min', 'function', 'MIN'),
        lg('f-count', 'function', 'COUNT'),
      ]},
      { label: '显示', items: [
        lg('toggle-formula', 'function', '显示公式', { active: this.showFormula }),
      ]},
    ];

    const view = [
      { label: '显示', items: [
        lg('toggle-grid', 'grid', '网格线', { active: this.showGrid }),
        lg('freeze', 'freeze', '冻结首行', { active: this.freezeTop }),
        lg('toggle-side', 'sheet', '工作表栏', { active: this.app.sideOpen }),
      ]},
      { label: '显示比例', items: [
        lg('zoom-100', 'zoom-in', '100%'),
        lg('zoom-fit', 'fit', '适应窗口'),
      ]},
    ];

    return {
      tabs: [
        { id: 'home', label: '开始', groups: home },
        { id: 'insert', label: '插入', groups: insert },
        { id: 'formula', label: '公式', groups: formula },
        { id: 'view', label: '视图', groups: view },
      ]
    };
  }

  exec(id, arg) {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);

    const eachCell = (fn) => {
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) fn(r, c);
    };
    const styleSel = (patch) => {
      eachCell((r, c) => {
        const cell = this.ensureCell(r, c);
        cell.s = Object.assign({}, cell.s || {}, patch);
        if (patch.fmt) { delete cell.s.formatCode; delete cell.s.dec; }
      });
      this.render();
      this.markDirty();
    };
    const firstStyle = ((this.getCell(r1, c1) || {}).s) || {};

    switch (id) {
      case 'bold': styleSel({ b: !firstStyle.b }); break;
      case 'italic': styleSel({ i: !firstStyle.i }); break;
      case 'underline': styleSel({ u: !firstStyle.u }); break;
      case 'al-left': styleSel({ al: 'left' }); break;
      case 'al-center': styleSel({ al: 'center' }); break;
      case 'al-right': styleSel({ al: 'right' }); break;
      case 'wrap': styleSel({ wrap: !firstStyle.wrap }); break;
      case 'color': styleSel({ color: arg || '#1d2129' }); break;
      case 'fill': styleSel({ bg: arg || '#ffe58f' }); break;
      case 'fmt-general': this.clearFmt(); break;
      case 'fmt-number': styleSel({ fmt: 'number' }); break;
      case 'fmt-percent': styleSel({ fmt: 'percent' }); break;
      case 'fmt-currency': styleSel({ fmt: 'currency' }); break;

      case 'copy': this.copySelection(false); break;
      case 'cut': this.copySelection(true); break;
      case 'paste': this.app.pasteIntoSheet(); break;
      case 'clear': this.clearSelection(); break;

      case 'insert-row': this.insertRows(r1, r2 - r1 + 1); break;
      case 'insert-col': this.insertCols(c1, c2 - c1 + 1); break;
      case 'delete-row': this.deleteRows(r1, r2 - r1 + 1); break;
      case 'delete-col': this.deleteCols(c1, c2 - c1 + 1); break;

      case 'merge': this.toggleMerge(); break;
      case 'sort-asc': this.sortSel(true); break;
      case 'sort-desc': this.sortSel(false); break;

      case 'autosum':
      case 'f-sum': this.insertFn('SUM'); break;
      case 'f-avg': this.insertFn('AVERAGE'); break;
      case 'f-max': this.insertFn('MAX'); break;
      case 'f-min': this.insertFn('MIN'); break;
      case 'f-count': this.insertFn('COUNT'); break;
      case 'toggle-formula': this.showFormula = !this.showFormula; this.render(); this.app.refreshRibbon(); break;

      case 'add-sheet': this.addSheet(); break;
      case 'rename-sheet': this.renameSheet(this.active); break;
      case 'delete-sheet': this.deleteSheet(this.active); break;

      case 'toggle-grid': this.showGrid = !this.showGrid; this.table.classList.toggle('nogrid', !this.showGrid); this.app.refreshRibbon(); break;
      case 'freeze': this.freezeTop = !this.freezeTop; this.applyFreeze(); this.app.refreshRibbon(); break;
      case 'toggle-side': this.app.toggleSide(); break;
      case 'zoom-100': this.app.setZoom(1); break;
      case 'zoom-fit': this.app.setZoom('fit'); break;
      default: toast('暂不支持该操作');
    }
  }

  clearFmt() {
    for (let r = Math.min(this.sel.r, this.sel.r2); r <= Math.max(this.sel.r, this.sel.r2); r++) {
      for (let c = Math.min(this.sel.c, this.sel.c2); c <= Math.max(this.sel.c, this.sel.c2); c++) {
        const cell = this.getCell(r, c);
        if (cell && cell.s) { cell.s = Object.assign({}, cell.s); delete cell.s.fmt; delete cell.s.dec; delete cell.s.formatCode; }
      }
    }
    this.render();
    this.markDirty();
  }

  setFontSize(px) {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const cell = this.ensureCell(r, c);
      cell.s = Object.assign({}, cell.s || {}, { fs: px });
    }
    this.render();
    this.markDirty();
  }

  insertRows(at, n) { this.resize('r', at, n, true); }
  deleteRows(at, n) { this.resize('r', at, n, false); }
  insertCols(at, n) { this.resize('c', at, n, true); }
  deleteCols(at, n) { this.resize('c', at, n, false); }

  resize(axis, at, n, insert) {
    const sheet = this.sheet;
    const rows = axis === 'r';
    const span = rows ? 'rs' : 'cs';
    const size = gridSize(sheet);
    const limit = rows ? ROWS : COLS;
    const length = rows ? size.rows : size.cols;
    if (insert && at < length && length + n > limit) {
      toast('插入后将超出编辑范围，未更改原表。', 'warn');
      return;
    }
    for (const owner of this.sheets) {
      owner.cells.forEach(row => row?.forEach(cell => {
        if (cell?.f) cell.f = shiftReferences(cell.f, {
          owner: owner.name, target: sheet.name, axis, at, n, insert
        });
      }));
    }
    const shift = values => {
      if (at >= values.length) return;
      if (insert) values.splice(at, 0, ...Array(n).fill(null));
      else values.splice(at, n);
    };
    if (rows) shift(sheet.cells);
    else {
      sheet.cells.forEach(row => { if (row) shift(row); });
      const widths = [];
      Object.assign(widths, sheet.cols);
      shift(widths);
      sheet.cols = Object.fromEntries(Object.entries(widths).filter(([, width]) => width));
    }
    // 间隔使用左闭右开坐标，保证插入、部分删除和整段删除得到一致的合并范围。
    const move = p => insert ? (p >= at ? p + n : p) : Math.max(p - n, Math.min(p, at));
    sheet.merges = sheet.merges.flatMap(m => {
      const start = move(m[axis]);
      const end = m[axis] + m[span];
      const width = (insert && end === at ? end : move(end)) - start;
      const next = { ...m, [axis]: start, [span]: width };
      return width > 0 && next.rs * next.cs > 1 ? [next] : [];
    });
    this.render();
    this.markDirty();
  }

  toggleMerge() {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    const s = this.sheet;
    const idx = (s.merges || []).findIndex(m => m.r === r1 && m.c === c1);
    if (idx >= 0) {
      s.merges.splice(idx, 1);
    } else {
      if (r1 === r2 && c1 === c2) { toast('请先选择多个单元格再合并'); return; }
      s.merges = (s.merges || []).filter(m => !(m.r <= r2 && m.r + m.rs > r1 && m.c <= c2 && m.c + m.cs > c1));
      s.merges.push({ r: r1, c: c1, rs: r2 - r1 + 1, cs: c2 - c1 + 1 });
    }
    this.render();
    this.markDirty();
  }

  sortSel(asc) {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    if (r2 - r1 < 1) { toast('请选择至少两行再排序'); return; }
    if (this.sheet.merges.some(m => m.r <= r2 && m.r + m.rs > r1 && m.c <= c2 && m.c + m.cs > c1)) {
      toast('选区包含合并单元格，请先取消合并再排序。', 'warn');
      return;
    }
    const keyC = this.sel.c;
    const rows = [];
    for (let r = r1; r <= r2; r++) {
      try { rows.push({ r, key: this.valueOf(r, keyC) }); }
      catch { toast('排序列含有公式错误，未更改数据。', 'warn'); return; }
    }
    rows.sort((a, b) => {
      const x = a.key == null ? '' : a.key, y = b.key == null ? '' : b.key;
      if (x === '' || y === '') return Number(x === '') - Number(y === '');
      if (typeof x === 'number' && typeof y === 'number') return asc ? x - y : y - x;
      return asc ? String(x).localeCompare(String(y), 'zh-CN') : String(y).localeCompare(String(x), 'zh-CN');
    });
    // 按原行号读取快照，按选区顺序写回。不能把结果重新写到排序前的原行号。
    const snapshot = rows.map(({ r }) => (this.sheet.cells[r] || []).slice(c1, c2 + 1));
    snapshot.forEach((cells, i) => {
      const row = this.sheet.cells[r1 + i] ??= [];
      for (let k = 0; k <= c2 - c1; k++) {
        const cell = cells[k] ?? null;
        if (cell?.f) cell.f = shiftReferences(cell.f, { rowOffset: r1 + i - rows[i].r });
        row[c1 + k] = cell;
      }
    });
    this.render();
    this.markDirty();
    toast('已按 ' + colName(keyC) + ' 列' + (asc ? '升序' : '降序') + '排序', 'ok');
  }

  insertFn(name) {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    let target, expr;
    if (r1 === r2 && c1 === c2) {
      let top = r1;
      while (top > 0) {
        let v;
        try { v = this.valueOf(top - 1, c1); }
        catch { toast('计算区域内存在公式错误，请先核对。', 'warn'); return; }
        if (v == null || v === '') break;
        top--;
      }
      if (top === r1) { toast('请选择要计算的区域，或在数字列下方使用'); return; }
      target = { r: r1, c: c1 };
      expr = `${name}(${colName(c1)}${top + 1}:${colName(c1)}${r1})`;
    } else {
      target = { r: r2 + 1, c: c1 };
      expr = `${name}(${colName(c1)}${r1 + 1}:${colName(c2)}${r2 + 1})`;
    }
    if (target.r >= ROWS) { toast('求和结果超出工作表范围。', 'warn'); return; }
    if (this.getCell(target.r, target.c)?.v != null || this.getCell(target.r, target.c)?.f) {
      if (!confirm('结果单元格已有内容，确定覆盖吗？')) return;
    }
    this.setCellValue(target.r, target.c, '=' + expr);
    this.sel = { r: target.r, c: target.c, r2: target.r, c2: target.c };
    this.gotoRow(target.r);
    toast('已插入 ' + expr, 'ok');
  }

  addSheet() {
    let n = this.sheets.length + 1;
    while (this.resolveSheet('Sheet' + n)) n++;
    this.sheets.push(newSheet('Sheet' + n));
    this.switchSheet(this.sheets.length - 1);
    this.markDirty();
  }

  renameSheet(i) {
    const sheet = this.sheets[i];
    if (!sheet) return;
    const name = prompt('工作表名称', sheet.name)?.trim();
    if (!name || name === sheet.name) return;
    if (name.length > 31 || /[\\/:*?\[\]\x00-\x1F]|^'|'$/.test(name)) {
      toast('工作表名最长 31 个字符，不能包含 \\ / : * ? [ ] 或首尾单引号。', 'warn');
      return;
    }
    if (this.sheets.some(s => s !== sheet && s.name.toLowerCase() === name.toLowerCase())) {
      toast('已有同名工作表。', 'warn'); return;
    }
    // 跳过双引号文本，重命名时同步更新带引号和不带引号的内部工作表引用。
    const oldName = sheet.name.toLowerCase();
    const quoted = "'" + name.replace(/'/g, "''") + "'!";
    const names = /"(?:[^"]|"")*"|'((?:[^']|'')+)'!|([\w.\u4e00-\u9fff]+)!/g;
    this.sheets.forEach(sh => sh.cells.forEach(row => row?.forEach(cell => {
      if (cell?.f) cell.f = cell.f.replace(names, (text, a, b) => {
        const ref = a?.replace(/''/g, "'") || b;
        return ref?.toLowerCase() === oldName ? quoted : text;
      });
    })));
    sheet.name = name;
    this.renderTabs();
    this.render();
    this.app.renderSide();
    this.markDirty();
  }

  deleteSheet(i) {
    if (this.sheets.length <= 1) { toast('至少保留一个工作表'); return; }
    if (!this.sheets[i] || !confirm('确定删除工作表“' + this.sheets[i].name + '”？引用该表的公式将失效。')) return;
    this.flushEdits();
    this.sheets.splice(i, 1);
    this.switchSheet(Math.min(this.active - Number(i < this.active), this.sheets.length - 1));
    this.markDirty();
  }

  applyFreeze() {
    if (!this.table) return;
    this.table.classList.toggle('freeze1', !!this.freezeTop);
    toast(this.freezeTop ? '已冻结当前页首行' : '已取消冻结');
  }

  /* --------- 状态 --------- */
  status() {
    const r1 = Math.min(this.sel.r, this.sel.r2), r2 = Math.max(this.sel.r, this.sel.r2);
    const c1 = Math.min(this.sel.c, this.sel.c2), c2 = Math.max(this.sel.c, this.sel.c2);
    let sum = 0, numericCount = 0, count = 0;
    const cells = this.sheet.cells;
    for (let r = r1; r <= Math.min(r2, cells.length - 1); r++) {
      if (!cells[r]) continue;
      for (let c = c1; c <= Math.min(c2, cells[r].length - 1); c++) {
        if (!cells[r][c]) continue;
        let v;
        try { v = this.valueOf(r, c); } catch { continue; }
        if (v != null && v !== '') count++;
        if (typeof v === 'number') { numericCount++; sum += v; }
      }
    }
    const avg = numericCount ? sum / numericCount : 0;
    const out = [`单元格 ${this.selRangeName()}`];
    if (count) {
      out.push(`计数 ${count}`);
      if (numericCount) {
        out.push(`求和 ${Math.round(sum * 1e6) / 1e6}`);
        out.push(`平均 ${Math.round(avg * 1e4) / 1e4}`);
      }
    }
    out.push(`工作表 ${this.sheet.name}`);
    return out;
  }

  side() {
    const html = this.sheets.map((s, i) =>
      `<div class="side-item ${i === this.active ? 'active' : ''}" data-sheet="${i}">${escapeText(s.name)}</div>`
    ).join('') + `<div class="side-empty" style="margin-top:10px">右键底部标签可重命名或删除工作表。</div>`;
    return { title: '工作表', html };
  }

  onSideClick(el) {
    if (el.dataset.sheet != null) this.switchSheet(+el.dataset.sheet);
  }

  /* --------- 导出 --------- */
  async save({ as = false } = {}) {
    const title = baseName(this.app.getFileName()) || '未命名表格';
    this.flushEdits();
    const out = await writeWorkbook(this.sheets, this.date1904, (r, c, sheet) => this.valueOf(r, c, null, sheet));
    const name = safeName(title, 'xlsx');
    return downloadBlob(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
      name, { saveAs: as });
  }

  printRange() {
    const last = Math.min(this.rowCount(), this.pageStart + this.pageSize());
    return `仅打印当前页第 ${this.pageStart + 1}–${last} 行，工作表数据截至第 ${this.dataRows()} 行`;
  }

  // 从工作表读取完整内容，独立于当前显示的分段。CSV、HTML 只导出表格计算结果。
  exportText(ext, title) {
    const { rows, cols } = gridSize(this.sheet);
    const lines = [];
    const csv = ext === 'csv';
    for (let r = 0; r < rows; r++) {
      const fields = [];
      for (let c = 0; c < cols; c++) {
        const value = this.displayOf(r, c);
        fields.push(csv ? quoteField(value, ',') : '<td>' + escapeText(value) + '</td>');
      }
      lines.push(csv ? fields.join(',') : '<tr>' + fields.join('') + '</tr>');
    }
    if (csv) return '\ufeff' + lines.join('\r\n');
    return `<!doctype html><meta charset="utf-8"><title>${escapeText(title)}</title>
<style>table{border-collapse:collapse;font-family:"Microsoft YaHei"}td{border:1px solid #ccc;padding:4px 8px;font-size:12px;white-space:pre-wrap}</style>
<table>${lines.join('')}</table>`;
  }

  async exportAs(ext) {
    this.flushEdits();
    if (ext === 'pdf') {
      if (this.rowCount() > this.pageSize() && !confirm(this.printRange() + '。如需全表请另存为 XLSX、CSV 或 HTML。继续打印吗？')) return;
      window.print();
      return;
    }
    if (ext !== 'csv' && ext !== 'html') throw new Error('该表格导出格式暂不支持。');
    const title = baseName(this.app.getFileName()) || '未命名表格';
    const content = this.exportText(ext, title);
    const file = new Blob([content], { type: 'text/' + ext + ';charset=utf-8' });
    return downloadBlob(file, safeName(title + '-' + this.sheet.name, ext), { saveAs: true });
  }

  setZoom(z) {
    this.zoom = z;
    this.table.style.zoom = z;
  }
  zoomToFit() {
    let width = 44;
    for (let c = 0; c < Math.max(1, this.dataCols()); c++) width += this.sheet.cols[c] || 88;
    return Math.min(1, this.scroll.clientWidth / width);
  }
}

function escapeText(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
