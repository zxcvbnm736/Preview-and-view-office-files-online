/* 外壳：文件打开、功能区渲染、状态栏、菜单、快捷键 */

import { $, $$, toast, escapeHtml, openModal, closeModal, clamp } from './common.js';
import { fetchAttachment, describeFile, reportPreview, allowedSource } from './attachments.js';
import { WordEditor } from './word.js';
import { SheetEditor } from './sheet.js';
import { ImageEditor } from './image.js';

const EDITORS = { doc: WordEditor, sheet: SheetEditor, image: ImageEditor };
const KIND_NAME = { doc: 'Word', sheet: 'Excel', image: '图片' };

const SWATCHES = ['#1d2129', '#e54646', '#f5a524', '#17a673', '#2f6bff', '#7c5cff',
  '#ffffff', '#ffe58f', '#ffd6e7', '#d6f5e3', '#dce8ff', '#e8e2ff'];

class App {
  constructor() {
    this.stage = $('#stage');
    this.ribbonEl = $('#ribbon');
    this.tabsEl = $('#ribbonTabs');
    this.statusEl = $('#statusbar');
    this.sideEl = $('#side');
    this.panelEl = $('#panel');
    this.menuEl = $('#menuPop');
    this.editor = null;
    this.kind = null;
    this.fileName = '未命名文档';
    this.activeTab = {};
    this.sideOpen = false;
    this.panelKind = null;
    this.dirty = false;
    this.pending = null;
    this.saving = null;
    this.revision = 0;
  }

  /* ================= 初始化 ================= */
  init() {
    this.bindChrome();
    this.bindDrop();

    const params = new URLSearchParams(location.search);
    const src = params.get('src');
    const name = params.get('name') || '';
    const action = params.get('action') || '';
    if (src) {
      // 下载链接可能带短效参数，读取后从地址栏移除，刷新也不会重复接管下载。
      history.replaceState(null, '', location.pathname);
      void this.openUrl(src, name, { action, downloadId: params.get('downloadId') });
    }
    this.refreshChrome();
  }

  bindChrome() {
    $('#newDoc').onclick = () => this.newBlank('doc');
    $('#newSheet').onclick = () => this.newBlank('sheet');
    $('#cancelLoad').onclick = () => this.cancelLoading();
    $('#btnOpen').onclick = () => this.pickFile();
    $('#btnSave').onclick = () => this.save();
    $('#btnSaveAs').onclick = () => this.saveAs();
    $('#btnUndo').onclick = () => this.execSilent('undo');
    $('#btnRedo').onclick = () => this.execSilent('redo');
    $('#btnPick').onclick = () => this.pickFile();
    $('#filePicker').onchange = (e) => {
      const f = e.target.files[0];
      if (f) this.openFile(f);
      e.target.value = '';
    };

    $$('.tb-menu').forEach(b => {
      b.onclick = (e) => { e.stopPropagation(); this.showMainMenu(b.dataset.menu, b); };
    });

    this.setupInterceptToggle();

    $('#fileTitle').addEventListener('change', (e) => {
      this.setFileName(e.target.value.trim() || this.fileName);
      if (this.editor) this.editor.name = this.fileName;
    });
    $('#fileTitle').addEventListener('keydown', (e) => { if (e.key === 'Enter') e.target.blur(); });

    this.tabsEl.addEventListener('click', (e) => {
      const t = e.target.closest('.rt-tab');
      if (!t) return;
      this.activeTab[this.kind] = t.dataset.tab;
      this.renderRibbon();
    });

    this.ribbonEl.addEventListener('mousedown', (e) => {
      if (e.target.closest('.rb-item')) e.preventDefault();
    });
    this.ribbonEl.addEventListener('click', (e) => {
      const btn = e.target.closest('.rb-item');
      if (!btn) return;
      const cmd = btn.dataset.cmd;
      if (btn.dataset.picker) {
        this.showColorPicker(btn, (color) => this.editor.exec(cmd, color));
        return;
      }
      if (cmd === 'line-sp') {
        this.showMenu(btn, [1, 1.15, 1.5, 1.75, 2, 2.5, 3].map(v => ({
          label: '行距 ' + v, cmd: () => this.editor.setLineHeight(v)
        })));
        return;
      }
      if (cmd === 'save') { this.saveAs(); return; }
      this.editor.exec(cmd);
    });
    this.ribbonEl.addEventListener('change', (e) => {
      const id = e.target.id;
      if (id === 'fcFont') this.editor.setFontFamily(e.target.value);
      else if (id === 'fcSize') this.editor.applyFontSize(+e.target.value);
      else if (id === 'shSize') this.editor.setFontSize(+e.target.value);
      else if (id === 'ocrLang') this.editor.ocrLang = e.target.value;
    });

    this.sideEl.addEventListener('click', (e) => {
      if (e.target.closest('[data-side-close]')) { this.toggleSide(false); return; }
      const item = e.target.closest('.side-item');
      if (item && this.editor && this.editor.onSideClick) this.editor.onSideClick(item);
    });
    this.panelEl.addEventListener('click', (e) => {
      if (e.target.closest('[data-panel-close]')) this.closePanel();
    });

    document.addEventListener('click', (e) => {
      if (!this.menuEl.hidden && !this.menuEl.contains(e.target) && !e.target.closest('.tb-menu')) {
        this.menuEl.hidden = true;
      }
    });

    document.addEventListener('keydown', (e) => this.onKeyDown(e));
    window.addEventListener('beforeunload', (e) => {
      this.editor?.flushEdits?.();
      if (this.hasUnsavedChanges()) { e.preventDefault(); e.returnValue = ''; }
    });
    this.ribbonEl.addEventListener('scroll', () => this.updateOverflow(), { passive: true });
    window.addEventListener('resize', () => {
      this.updateOverflow();
      this.menuEl.hidden = true;
      if (this.kind === 'image' && this.editor?.fitMode) this.editor.applyZoom();
      if (this.fitDocument && this.kind === 'doc') this.setZoom('fit');
    });
  }

  /* 「下载即预览」开关：接管后台系统附件下载 */
  async setupInterceptToggle() {
    const btn = $('#btnIntercept');
    const store = globalThis.chrome?.storage;
    if (!store?.local) { btn.hidden = true; return; }
    const apply = on => {
      btn.classList.toggle('on', on);
      btn.setAttribute('aria-pressed', String(on));
      btn.title = on ? '下载即预览已开启，点击关闭。已经下载完成的文件会保留。' : '下载即预览已关闭，点击开启';
    };
    btn.disabled = true;
    store.onChanged.addListener((changes, scope) => {
      if (scope === 'local' && changes.interceptDownloads) apply(changes.interceptDownloads.newValue !== false);
    });
    try {
      const { interceptDownloads } = await store.local.get({ interceptDownloads: true });
      apply(interceptDownloads !== false);
    } catch {
      btn.title = '无法读取设置，请刷新扩展页面。';
      return;
    }
    btn.disabled = false;
    btn.onclick = async () => {
      btn.disabled = true;
      const on = !btn.classList.contains('on');
      try {
        await store.local.set({ interceptDownloads: on });
        apply(on);
        toast(on ? '已开启下载即预览' : '已关闭下载即预览，附件将正常下载', 'ok');
      } catch {
        toast('设置保存失败，请刷新后重试', 'err');
      } finally {
        btn.disabled = false;
      }
    };
  }

  bindDrop() {
    let overlay = null;
    const show = () => {
      if (overlay) return;
      overlay = document.createElement('div');
      overlay.className = 'drag-overlay';
      overlay.innerHTML = '<span>松开鼠标，用 Office 预览器打开</span>';
      document.body.appendChild(overlay);
    };
    const hide = () => { if (overlay) { overlay.remove(); overlay = null; } };

    window.addEventListener('dragover', (e) => {
      if (!e.dataTransfer || !Array.from(e.dataTransfer.types).includes('Files')) return;
      e.preventDefault();
      show();
      const da = $('#dropArea');
      if (da) da.classList.add('hot');
    });
    window.addEventListener('dragleave', (e) => {
      if (e.relatedTarget) return;
      hide();
      const da = $('#dropArea');
      if (da) da.classList.remove('hot');
    });
    window.addEventListener('drop', (e) => {
      if (!e.dataTransfer) return;
      e.preventDefault();
      hide();
      const da = $('#dropArea');
      if (da) da.classList.remove('hot');
      const files = Array.from(e.dataTransfer.files || []);
      if (files.length) this.openFile(files[0]);
    });
  }

  /* ================= 文件 ================= */
  pickFile() { $('#filePicker').click(); }

  openFile(file, name) {
    return this.loadFile(() => describeFile(file, name));
  }

  async openUrl(url, name, { action = '', downloadId = null } = {}) {
    const ok = await this.loadFile(async signal => {
      const file = await fetchAttachment(url, name, signal);
      return describeFile(file);
    }, { url, downloadId, action });
    await reportPreview(downloadId, ok);
    return ok;
  }

  cancelLoading() {
    this.pending?.abort();
    this.pending = null;
    $('#loading').hidden = true;
  }

  async loadFile(read, { url, downloadId, action } = {}) {
    this.cancelLoading();
    const task = new AbortController();
    this.pending = task;
    $('#loading').hidden = false;
    let prepared;
    const timeout = url ? setTimeout(() => task.abort('timeout'), 60000) : null;
    try {
      const source = await read(task.signal);
      if (task.signal.aborted) throw task.signal.reason;
      clearTimeout(timeout);
      prepared = this.prepare(source.kind, source.name);
      await prepared.editor.load(source.file, source.name);
      // 解析期间仍可操作原文件。只在新文件可用时确认是否放弃当前编辑。
      if (this.pending !== task || !this.canReplace()) return false;
      const editor = prepared.editor;
      this.activate(prepared);
      prepared = null;
      if (action === 'ocr' && this.kind === 'image') void editor.runOCR();
      return true;
    } catch (error) {
      if (this.pending !== task) return false;
      const message = task.signal.reason === 'timeout' ? '读取附件超时，请检查网络后重试。'
        : error?.message || '文件打开失败，请检查文件后重试。';
      if (url) this.showAttachmentError(message, url, downloadId != null);
      else toast(message, 'err', 5500);
      return false;
    } finally {
      clearTimeout(timeout);
      if (prepared) prepared.editor.destroy?.();
      if (this.pending === task) {
        this.pending = null;
        $('#loading').hidden = true;
      }
    }
  }

  showAttachmentError(message, url, intercepted) {
    const manual = !intercepted && allowedSource(url) && /^https?:/i.test(url) && globalThis.chrome?.downloads;
    const hint = intercepted
      ? '原下载已保留。请检查浏览器下载列表，也可以把本地文件拖入窗口。'
      : '可以在原页面下载文件，再拖入此窗口。';
    openModal(`<h3>附件暂时无法预览</h3><p>${escapeHtml(message)}</p><p>${hint}</p>
      <div class="modal-foot"><button class="btn-line" data-close>关闭</button>
        ${manual ? '<button class="btn-line primary" id="dlFallback">另行下载</button>' : ''}
      </div>`, { onMount: box => {
        if (!manual) return;
        $('#dlFallback', box).onclick = async () => {
          closeModal();
          try { await chrome.downloads.download({ url, saveAs: true }); }
          catch { toast('已取消或无法启动下载，请返回原页面。', 'warn'); }
        };
      } });
  }

  // 先在独立 DOM 中构建编辑器。加载失败、取消或被下一次打开取代时，不触碰当前工作区。
  prepare(kind, name) {
    const stage = document.createElement('main');
    const noop = () => {};
    const staging = {
      stage, panelEl: stage, ribbonEl: stage, sideOpen: false,
      getFileName: () => name, refreshStatus: noop, refreshRibbonState: noop,
      refreshRibbon: noop, renderSide: noop, setDirty: noop
    };
    const editor = new EDITORS[kind](staging);
    editor.name = name;
    try {
      editor.mount();
      return { editor, stage, kind, name };
    } catch (error) {
      editor.destroy?.();
      throw error;
    }
  }

  hasUnsavedChanges() {
    return this.dirty || !!this.editor?.ocrEdited;
  }

  canReplace() {
    this.editor?.flushEdits?.();
    if (!this.hasUnsavedChanges()) return true;
    const hint = this.editor?.ocrEdited ? '校对过的文字尚未导出 TXT。' : '当前文件有未保存的修改。';
    return confirm(hint + '确定放弃未保存的修改吗？');
  }

  resetPanels() {
    this.closePanel();
    this.sideOpen = false;
    this.sideEl.classList.remove('open');
    this.sideEl.replaceChildren();
    this.menuEl.hidden = true;
    closeModal();
  }

  activate({ editor, stage, kind, name }) {
    this.editor?.destroy?.();
    this.editor = null;
    this.resetPanels();
    this.stage.replaceWith(stage);
    this.stage = stage;
    stage.id = 'stage';
    this.editor = editor;
    editor.app = this;
    this.kind = kind;
    this.setDirty(false);
    this.setFileName(name);
    $('#welcome').classList.add('hide');
    this.activeTab[kind] = editor.ribbon().tabs[0]?.id;
    this.refreshChrome();
    // 新节点挂到页面后才能量取实际窗口和文档尺寸。
    this.fitDocument = kind === 'doc' && stage.clientWidth < 830;
    if (this.fitDocument) this.setZoom('fit');
    editor.updateDividers?.();
    if (editor.fitMode) editor.applyZoom();
    this.refreshStatus();
    if (/\.(docm|xlsm)$/i.test(name)) toast('另存为普通文档或工作簿时不会保留宏，请保留原件。', 'warn', 6500);
  }

  newBlank(kind) {
    if (!this.canReplace()) return;
    this.cancelLoading();
    const next = this.prepare(kind, kind === 'sheet' ? '新建表格.xlsx' : '新建文档.docx');
    if (kind === 'doc') next.editor.body.innerHTML = '<p><br></p>';
    this.activate(next);
    if (kind === 'doc') this.editor.focusDoc();
    else this.editor.scroll.focus();
  }

  setFileName(name) {
    this.fileName = name;
    $('#fileTitle').value = name;
    $('#fileType').textContent = KIND_NAME[this.kind] || '';
    document.title = this.editor ? name + ' · Office 预览器' : 'Office 预览器';
  }

  getFileName() { return this.fileName; }

  setDirty(value) {
    if (value) this.revision++;
    this.dirty = !!value;
    $('#dirtyDot').hidden = !this.hasUnsavedChanges();
  }

  updateActions() {
    $('#fileTitle').disabled = !this.editor;
    $('#btnSave').disabled = $('#btnSaveAs').disabled = !this.editor || this.saving === this.editor;
    $('#btnUndo').disabled = $('#btnRedo').disabled = this.kind !== 'doc' || !!this.editor?.readOnly;
  }

  /* ================= 功能区 ================= */
  refreshChrome() {
    this.updateActions();
    if (!this.editor) {
      this.tabsEl.innerHTML = '';
      this.ribbonEl.innerHTML = '';
      this.statusEl.innerHTML = '';
      this.sideEl.classList.remove('open');
      return;
    }
    this.renderRibbon();
    this.refreshStatus();
    this.renderSide();
  }

  renderRibbon() {
    this.updateActions();
    const cfg = this.editor.ribbon();
    const activeId = this.activeTab[this.kind] || cfg.tabs[0].id;
    if (!cfg.tabs.some(t => t.id === activeId)) this.activeTab[this.kind] = cfg.tabs[0].id;
    const tab = cfg.tabs.find(t => t.id === this.activeTab[this.kind]) || cfg.tabs[0];

    this.tabsEl.innerHTML = cfg.tabs
      .map(t => `<button class="rt-tab ${t.id === tab.id ? 'active' : ''}" data-tab="${t.id}">${t.label}</button>`)
      .join('');

    this.ribbonEl.innerHTML = tab.groups.map(g => `
      <div class="rb-group">
        <div class="rb-body">${g.items.map(it => this.itemHtml(it)).join('')}</div>
        <div class="rb-label">${g.label === ' ' ? '' : (g.label || '')}</div>
      </div>`).join('');

    // 内容超出宽度时，右侧淡出提示可横向滚动
    requestAnimationFrame(() => this.updateOverflow());
  }

  updateOverflow() {
    const el = this.ribbonEl;
    el.classList.toggle('overflowing', el.scrollWidth - el.scrollLeft > el.clientWidth + 2);
  }

  itemHtml(it) {
    if (it.combo) return `<div class="rb-combo">${it.combo}</div>`;
    if (it.col) {
      return `<div class="rb-col">${it.col.map(row => Array.isArray(row)
        ? `<div style="display:flex;gap:1px">${row.map(x => this.itemHtml(x)).join('')}</div>`
        : this.itemHtml(row)).join('')}</div>`;
    }
    const cls = ['rb-item', it.size === 'sm' ? 'sm' : '', it.active ? 'on' : ''].filter(Boolean).join(' ');
    const ic = it.icon ? `<svg class="ic"><use href="#i-${it.icon}"/></svg>` : '';
    const label = it.label ? `<span>${it.label}</span>` : '';
    const title = (it.title || it.label || '').replace(/"/g, '');
    const picker = it.picker ? ` data-picker="${it.picker}"` : '';
    return `<button class="${cls}" data-cmd="${it.id}"${picker} title="${title}">${ic}${label}</button>`;
  }

  refreshRibbon() { if (this.editor) this.renderRibbon(); }

  refreshRibbonState() {
    if (!this.editor) return;
    const cfg = this.editor.ribbon();
    const tab = cfg.tabs.find(t => t.id === this.activeTab[this.kind]) || cfg.tabs[0];
    const map = new Map();
    const walk = (items) => items.forEach(it => {
      if (it.id) map.set(it.id, it.active);
      if (it.col) it.col.forEach(r => Array.isArray(r) ? r.forEach(x => x.id && map.set(x.id, x.active)) : (r.id && map.set(r.id, r.active)));
    });
    tab.groups.forEach(g => walk(g.items));
    $$('.rb-item[data-cmd]', this.ribbonEl).forEach(b => {
      b.classList.toggle('on', !!map.get(b.dataset.cmd));
    });
  }

  /* ================= 状态栏 ================= */
  refreshStatus() {
    if (!this.editor) { this.statusEl.innerHTML = ''; return; }
    $('#dirtyDot').hidden = !this.hasUnsavedChanges();
    let items = [];
    try { items = this.editor.status() || []; } catch (e) { items = []; }
    const zoomPct = Math.round(this.effectiveZoom() * 100);
    this.statusEl.innerHTML =
      items.map(t => `<span>${escapeHtml(t)}</span>`).join('<span class="sb-sep"></span>')
      + `<div class="sb-right">
           <button class="sb-btn" data-z="minus" title="缩小">−</button>
           <span class="sb-zoom" id="sbZoom">${zoomPct}%</span>
           <button class="sb-btn" data-z="plus" title="放大">＋</button>
           <button class="sb-btn" data-z="fit" title="适应窗口">
             <svg class="ic" style="width:14px;height:14px"><use href="#i-fit"/></svg>
           </button>
         </div>`;
    $$('[data-z]', this.statusEl).forEach(b => b.onclick = () => {
      const z = b.dataset.z;
      if (z === 'fit') this.setZoom('fit');
      else if (z === 'minus') this.setZoom(this.effectiveZoom() / 1.15);
      else this.setZoom(this.effectiveZoom() * 1.15);
    });
  }

  effectiveZoom() {
    if (!this.editor) return 1;
    return this.editor.zoom || 1;
  }

  setZoom(v) {
    const ed = this.editor;
    if (!ed) return;
    this.fitDocument = this.kind === 'doc' && v === 'fit';
    if (v === 'fit') {
      if (this.kind === 'image') { ed.fitMode = true; ed.applyZoom(); }
      else if (typeof ed.zoomToFit === 'function') ed.setZoom(clamp(ed.zoomToFit(), 0.3, 2));
    } else {
      ed.setZoom(clamp(+v, 0.2, 3));
    }
    this.refreshStatus();
  }

  /* ================= 侧栏 / 面板 ================= */
  toggleSide(force) {
    this.sideOpen = force === undefined ? !this.sideOpen : !!force;
    this.sideEl.classList.toggle('open', this.sideOpen);
    if (this.sideOpen) this.renderSide();
    if (this.fitDocument && this.kind === 'doc') this.setZoom('fit');
    this.refreshRibbonState();
  }

  renderSide() {
    if (!this.editor || !this.sideOpen) { this.sideEl.innerHTML = ''; return; }
    const s = this.editor.side ? this.editor.side() : null;
    if (!s) { this.sideEl.classList.remove('open'); this.sideOpen = false; return; }
    this.sideEl.innerHTML = `
      <div class="side-head"><span>${s.title}</span>
        <button class="panel-close" data-side-close title="关闭">
          <svg class="ic" style="width:14px;height:14px"><use href="#i-close"/></svg>
        </button>
      </div>
      <div class="side-body">${s.html}</div>`;
  }

  openPanel(kind) {
    this.panelKind = kind || 'main';
    if (this.kind === 'image') this.panelEl.classList.add('open');
    this.renderPanel();
    if (this.editor?.fitMode) this.editor.applyZoom();
  }

  closePanel() {
    this.panelKind = null;
    this.panelEl.classList.remove('open');
    this.panelEl.innerHTML = '';
    if (this.editor?.fitMode) this.editor.applyZoom();
  }

  renderPanel() {
    if (!this.panelKind || !this.editor || !this.editor.panel) { this.panelEl.innerHTML = ''; return; }
    if (!this.panelEl.classList.contains('open')) return;
    const p = this.editor.panel(this.panelKind);
    if (!p) return;
    this.panelEl.innerHTML = `
      <div class="panel-head"><span>${p.title}</span>
        <button class="panel-close" data-panel-close title="关闭">
          <svg class="ic" style="width:14px;height:14px"><use href="#i-close"/></svg>
        </button>
      </div>
      <div class="panel-body">${p.html}</div>`;
    if (this.editor.bindPanel) this.editor.bindPanel(this.panelKind, this.panelEl);
  }

  /* ================= 保存 ================= */
  save() { return this.exportFile(); }

  async exportFile(ext = '') {
    const editor = this.editor;
    if (!editor || this.saving === editor) return false;
    if (document.activeElement === $('#fileTitle')) $('#fileTitle').blur();
    editor.flushEdits?.();
    const revision = this.revision;
    this.saving = editor;
    this.updateActions();
    const native = !ext || ext === 'docx' || ext === 'xlsx';
    const full = native || (this.kind === 'image' && ['png', 'jpg'].includes(ext));
    try {
      const saved = native ? await editor.save({ as: !!ext }) : await editor.exportAs(ext);
      if (editor !== this.editor || ext === 'pdf') return true;
      if (saved === false) {
        toast('已发起下载，请检查浏览器下载列表。');
        return false;
      }
      if (full && revision === this.revision) {
        if ('dirty' in editor) editor.dirty = false;
        this.setDirty(false);
      }
      let msg = full && this.dirty ? '已保存副本，后续修改尚未保存' : '已导出副本，可在下载列表中查看';
      if (editor.ocrEdited) msg = '已导出图片。校对后的文字请单独导出 TXT。';
      toast(msg, 'ok');
      return true;
    } catch (error) {
      if (editor === this.editor) toast(error.message || '导出失败，请重试。', error.name === 'AbortError' ? 'warn' : 'err', 4200);
      return false;
    } finally {
      if (this.saving === editor) this.saving = null;
      this.updateActions();
    }
  }

  saveAs() {
    if (!this.editor || this.saving === this.editor) return;
    this.editor.flushEdits?.();
    const opts = {
      doc: [['docx', 'Word 文档 (.docx)'], ['pdf', '打印 / 导出 PDF'], ['txt', '纯文本 (.txt)'], ['html', '网页 (.html)']],
      sheet: [['xlsx', 'Excel 工作簿 (.xlsx)'], ['csv', '当前工作表 (.csv)'], ['pdf', '打印当前页 / 导出 PDF'], ['html', '当前工作表 (.html)']],
      image: [['png', 'PNG 图片'], ['jpg', 'JPEG 图片'], ['pdf', '打印 / 导出 PDF']]
    }[this.kind];
    openModal(`
      <h3>另存为</h3>
      <p>通过浏览器导出副本，原文件保持不变。复杂排版、宏及部分公式可能无法完整保留。</p>
      <div style="display:grid;gap:8px;margin-top:12px">
        ${opts.map(([ext, label], i) => `<button class="btn-line ${i === 0 ? 'primary' : ''}" data-ext="${ext}" style="height:38px;text-align:left;padding-left:14px">${label}</button>`).join('')}
      </div>
      <div class="modal-foot"><button class="btn-line" data-close>取消</button></div>`,
    { onMount: box => {
      $$('[data-ext]', box).forEach(button => button.onclick = () => {
        closeModal();
        return this.exportFile(button.dataset.ext);
      });
    } });
  }

  /* ================= 菜单 ================= */
  showMainMenu(kind, anchor) {
    if (kind === 'file') {
      const items = [
        { group: '文件' },
        { label: '打开文件…', kbd: 'Ctrl+O', cmd: () => this.pickFile() },
        { label: '新建空白文档', cmd: () => this.newBlank('doc') },
        { label: '新建空白表格', cmd: () => this.newBlank('sheet') },
        { sep: true },
        { label: '保存', kbd: 'Ctrl+S', cmd: () => this.save(), disabled: !this.editor },
        { label: '另存为…', kbd: 'Ctrl+Shift+S', cmd: () => this.saveAs(), disabled: !this.editor },
        { sep: true },
        { label: '关闭当前文件', cmd: () => this.closeFile(), disabled: !this.editor },
      ];
      this.showMenu(anchor, items, { align: 'left' });
    } else {
      openModal(`
        <h3>使用说明</h3>
        <p>可打开 DOCX、XLSX、XLS、CSV、TSV 和常见图片。旧版 DOC 请先转换为 DOCX。宏不会执行，另存时不保留。</p>
        <p>拖入本地文件，或用网页右键菜单打开附件。在线附件会向原站点请求文件，解析与图片文字识别在本机完成。</p>
        <p>开启“下载即预览”后，预览成功才会尝试取消仍在进行的附件下载。已下载的文件会保留。遇到登录页、一次性链接或临时链接时，可从下载目录拖入文件。</p>
        <p>Ctrl+O 打开，Ctrl+S 下载副本，Ctrl+Shift+S 另存为。文档可用 Ctrl+Z 撤销、Ctrl+Y 重做。图片可用 Ctrl+滚轮缩放。</p>
        <p>导出副本后，请复核复杂排版、公式和样式，保留原件。</p>
        <div class="modal-foot"><button class="btn-line primary" data-close>知道了</button></div>`);
    }
  }

  showMenu(anchor, items, { align = 'left' } = {}) {
    this.menuEl.innerHTML = items.map((it, idx) => {
      if (it.sep) return '<div class="mp-sep"></div>';
      if (it.group) return `<div class="mp-group">${it.group}</div>`;
      return `<button class="mp-item" data-i="${idx}" ${it.disabled ? 'disabled' : ''}>
        <span>${it.label}</span>${it.kbd ? `<span class="kbd">${it.kbd}</span>` : ''}
      </button>`;
    }).join('');
    this.menuEl.hidden = false;
    const r = anchor.getBoundingClientRect();
    const w = this.menuEl.offsetWidth;
    let left = align === 'right' ? r.right - w : r.left;
    left = clamp(left, 6, window.innerWidth - w - 6);
    this.menuEl.style.left = left + 'px';
    this.menuEl.style.top = Math.min(window.innerHeight - this.menuEl.offsetHeight - 8, r.bottom + 4) + 'px';
    $$('.mp-item', this.menuEl).forEach(b => {
      b.onclick = (ev) => {
        ev.stopPropagation();
        const it = items[+b.dataset.i];
        this.menuEl.hidden = true;
        if (it?.cmd && !it.disabled) it.cmd();
      };
    });
  }

  showColorPicker(anchor, cb) {
    this.menuEl.innerHTML = `<div style="padding:6px">
        <div style="display:grid;grid-template-columns:repeat(6,1fr);gap:6px">
          ${SWATCHES.map(c => `<button data-c="${c}" style="width:22px;height:22px;border-radius:4px;border:1px solid rgba(0,0,0,.12);background:${c}"></button>`).join('')}
        </div>
        <div style="display:flex;align-items:center;gap:8px;margin-top:10px">
          <input type="color" id="cpCustom" value="#2f6bff" style="width:30px;height:24px;border:none;padding:0;background:none" />
          <span style="font-size:12px;color:#8a919c">自定义颜色</span>
        </div>
      </div>`;
    this.menuEl.hidden = false;
    const r = anchor.getBoundingClientRect();
    this.menuEl.style.left = clamp(r.left, 6, window.innerWidth - 200) + 'px';
    this.menuEl.style.top = Math.min(window.innerHeight - 140, r.bottom + 4) + 'px';
    $$('[data-c]', this.menuEl).forEach(b => b.onclick = (ev) => {
      ev.stopPropagation();
      this.menuEl.hidden = true;
      cb(b.dataset.c);
    });
    const custom = $('#cpCustom', this.menuEl);
    if (custom) custom.onchange = () => { this.menuEl.hidden = true; cb(custom.value); };
  }

  showSheetMenu(e, index) {
    this.showMenu({ getBoundingClientRect: () => ({ left: e.clientX, right: e.clientX, bottom: e.clientY }) }, [
      { label: '重命名工作表', cmd: () => this.editor.renameSheet(index) },
      { label: '新建工作表', cmd: () => this.editor.addSheet() },
      { sep: true },
      { label: '删除工作表', cmd: () => this.editor.deleteSheet(index) }
    ]);
  }

  closeFile() {
    if (!this.canReplace()) return;
    this.cancelLoading();
    this.editor?.destroy?.();
    this.editor = null;
    this.kind = null;
    this.setDirty(false);
    this.stage.className = 'stage';
    this.stage.replaceChildren();
    this.resetPanels();
    this.setFileName('未命名文档');
    $('#welcome').classList.remove('hide');
    this.refreshChrome();
  }

  /* ================= 其它交互 ================= */
  execSilent(cmd) {
    if (!this.editor || this.kind !== 'doc' || this.editor.readOnly) return;
    this.editor.focusDoc();
    document.execCommand(cmd);
    this.editor.afterEdit();
  }

  toggleFullscreen() {
    if (document.fullscreenElement) document.exitFullscreen();
    else document.documentElement.requestFullscreen().catch(() => toast('无法进入全屏', 'warn'));
  }

  pasteIntoDoc() { return this.editor?.pasteFromClipboard(); }

  async pasteIntoSheet() {
    try {
      const editor = this.editor;
      const txt = await navigator.clipboard.readText();
      if (this.editor === editor) editor.pasteTsv(txt);
    } catch (e) {
      toast('浏览器未授权读取剪贴板，请用 Ctrl+V', 'warn');
    }
  }

  /* ================= 快捷键 ================= */
  onKeyDown(e) {
    if (e.defaultPrevented || e.isComposing) return;
    if (e.key === 'Escape') {
      if (!$('#modalMask').hidden) closeModal();
      else if (!this.menuEl.hidden) this.menuEl.hidden = true;
      else if (this.pending) this.cancelLoading();
      else if (this.panelKind && this.kind === 'image') this.closePanel();
      return;
    }
    if (!(e.ctrlKey || e.metaKey)) return;
    const k = e.key.toLowerCase();
    if (!$('#modalMask').hidden) {
      if (k === 's' || k === 'o') e.preventDefault();
      return;
    }
    if (k === 'o') { e.preventDefault(); this.pickFile(); return; }
    if (k === 's') {
      e.preventDefault();
      if (e.shiftKey) this.saveAs(); else this.save();
      return;
    }
    if (!this.editor || e.target === $('#fileTitle')) return;
    if (this.kind === 'doc' && (k === 'y' || (k === 'z' && e.shiftKey))) {
      e.preventDefault();
      this.execSilent('redo');
    }
  }
}

const app = new App();
window.__app = app;
app.init();
