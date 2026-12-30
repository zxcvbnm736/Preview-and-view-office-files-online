/* Word 文档编辑器（.docx 预览 / 编辑 / 导出） */

import { $, $$, toast, readAsArrayBuffer, readAsDataURL, downloadBlob, safeName, baseName, debounce, openModal, closeModal, escapeHtml } from './common.js';
import { buildDocx, docToText } from './docx-writer.js';

const PAGE_H = 1123;

const FONT_LIST = ['宋体', '仿宋', '黑体', '楷体', '微软雅黑', '等线', '思源宋体', '思源黑体', 'Arial', 'Calibri', 'Times New Roman', 'Georgia', 'Consolas'];
const SIZE_LIST = [10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 72];

export class WordEditor {
  constructor(app) {
    this.app = app;
    this.kind = 'doc';
    this.name = '未命名文档';
    this.zoom = 1;
    this.pages = 1;
    this.readOnly = false;
    this.showDividers = true;
    this.destroyed = false;
  }

  /* ---------------- 挂载 ---------------- */
  mount() {
    const stage = this.app.stage;
    stage.className = 'stage doc';
    stage.innerHTML = `
      <div class="page-holder">
        <div class="page" id="docPage">
          <div class="doc-body" id="docBody" contenteditable="true" spellcheck="false" role="textbox" aria-multiline="true" aria-label="文档正文"></div>
        </div>
      </div>`;

    this.page = $('#docPage', stage);
    this.body = $('#docBody', stage);

    // 输入事件只在可编辑根节点触发。立即记录修改，仅延后耗时的布局与大纲计算。
    this.scheduleLayout = debounce(() => {
      if (this.destroyed) return;
      this.updateDividers();
      this.app.refreshStatus();
      this.refreshOutline();
    }, 150);

    this.body.addEventListener('input', () => {
      if (this.typingSize) this.resolveFontSize(this.typingSize);
      this.markDirty();
      this.scheduleLayout();
    });
    this.body.addEventListener('load', this.scheduleLayout, true);
    this.body.addEventListener('blur', () => {
      const selection = window.getSelection();
      if (selection.rangeCount && this.body.contains(selection.getRangeAt(0).commonAncestorContainer)) {
        this.savedRange = selection.getRangeAt(0).cloneRange();
      }
    });
    this.body.addEventListener('mouseup', () => this.app.refreshRibbonState());
    this.body.addEventListener('paste', (e) => this.handlePaste(e));

    this.updateDividers();
  }

  destroy() {
    this.destroyed = true;
    this.savedRange = null;
  }

  markDirty() {
    if (this.destroyed || this.readOnly) return;
    this.app.setDirty(true);
  }

  /* ---------------- 载入 ---------------- */
  async load(file, name) {
    this.name = name || file.name;
    const buf = await readAsArrayBuffer(file);
    if (this.destroyed) return;
    let html = '';
    try {
      const res = await mammoth.convertToHtml({ arrayBuffer: buf }, {
        styleMap: [
          "p[style-name='Title'] => h1:fresh",
          "p[style-name='标题'] => h1:fresh",
          "p[style-name='Heading 1'] => h1:fresh",
          "p[style-name='Heading 2'] => h2:fresh",
          "p[style-name='Heading 3'] => h3:fresh"
        ],
        includeDefaultStyleMap: true,
        convertImage: mammoth.images.imgElement((image) => image.read('base64').then((b64) => ({
          src: 'data:' + image.contentType + ';base64,' + b64
        })))
      });
      html = res.value || '';
    } catch (e) {
      throw new Error('无法解析该文档，可能是旧版 .doc 或文件已损坏。请在 WPS/Word 中另存为 .docx 后重试。');
    }
    if (this.destroyed) return;
    this.body.innerHTML = cleanDocumentHtml(html) || '<p><br></p>';
    this.updateDividers();
    this.refreshOutline();
    this.app.refreshStatus();
  }

  /* ---------------- 页面分隔线 ---------------- */
  updateDividers() {
    $$('.page-divider, .page-num-badge', this.page).forEach(n => n.remove());
    const h = this.page.scrollHeight;
    this.pages = Math.max(1, Math.ceil(h / PAGE_H));
    if (!this.showDividers) return;
    for (let i = 1; i < this.pages; i++) {
      const d = document.createElement('div');
      d.className = 'page-divider';
      d.style.top = (i * PAGE_H) + 'px';
      this.page.appendChild(d);
      const n = document.createElement('div');
      n.className = 'page-num-badge';
      n.style.top = (i * PAGE_H) + 'px';
      n.textContent = '第 ' + (i + 1) + ' 页';
      this.page.appendChild(n);
    }
  }

  /* ---------------- 大纲 ---------------- */
  refreshOutline() {
    if (this.app.sideOpen) this.app.renderSide();
  }

  side() {
    const hs = $$('h1,h2,h3,h4,h5,h6', this.body);
    if (!hs.length) {
      return { title: '文档大纲', html: '<div class="side-empty">文档里还没有标题。<br>选中一段文字后点「开始 → 标题 1」即可生成大纲。</div>' };
    }
    const html = hs.map((h, i) => {
      const lvl = +h.tagName[1];
      return `<div class="side-item lvl${lvl}" data-h="${i}">${escapeHtml(h.textContent.trim().slice(0, 40) || '（空标题）')}</div>`;
    }).join('');
    return { title: '文档大纲', html };
  }

  onSideClick(el) {
    const i = el.dataset.h;
    if (i == null) return;
    const h = $$('h1,h2,h3,h4,h5,h6', this.body)[+i];
    if (h) h.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  /* ---------------- 功能区配置 ---------------- */
  ribbon() {
    const q = (c) => { try { return document.queryCommandState(c); } catch (e) { return false; } };
    const lg = (id, ic, label, opt = {}) => ({ id, icon: ic, label, size: 'lg', ...opt });
    const sm = (id, ic, label, opt = {}) => ({ id, icon: ic, label, size: 'sm', ...opt });

    const home = [
      { label: '剪贴板', items: [
        lg('paste', 'paste', '粘贴'),
        { col: [sm('cut', 'cut', '剪切'), sm('copy', 'copy', '复制')] }
      ]},
      { label: '字体', items: [
        { combo: `<div style="display:flex;gap:4px;align-items:center">
          <select class="rb-select" id="fcFont" title="字体" style="width:98px">${FONT_LIST.map(f => `<option>${f}</option>`).join('')}</select>
          <select class="rb-select" id="fcSize" title="字号" style="width:58px">${SIZE_LIST.map(s => `<option ${s === 12 ? 'selected' : ''}>${s}</option>`).join('')}</select>
        </div>` },
        { col: [sm('font-inc', 'aplus', '增大字号'), sm('font-dec', 'aminus', '减小字号')] },
        { col: [
          [sm('bold', 'bold', 'B', { active: q('bold'), title: '加粗 Ctrl+B' }),
           sm('italic', 'italic', 'I', { active: q('italic'), title: '斜体 Ctrl+I' }),
           sm('underline', 'underline', 'U', { active: q('underline'), title: '下划线 Ctrl+U' })],
          [sm('strike', 'strike', 'S', { active: q('strikeThrough'), title: '删除线' }),
           sm('sup', 'sup', '上标'), sm('sub', 'sub', '下标')]
        ]},
        { col: [
          [sm('color', 'fontcolor', '字色', { picker: 'fore' }), sm('hilite', 'highlight', '高亮', { picker: 'back' })],
          [sm('clear-format', 'clear', '清除格式')]
        ]},
      ]},
      { label: '段落', items: [
        { col: [
          [sm('al-left', 'al-left', '', { active: q('justifyLeft') }), sm('al-center', 'al-center', '', { active: q('justifyCenter') }),
           sm('al-right', 'al-right', '', { active: q('justifyRight') }), sm('al-justify', 'al-justify', '', { active: q('justifyFull') })],
          [sm('bullets', 'bullets', '项目符号', { active: q('insertUnorderedList') }), sm('numbering', 'numbering', '编号', { active: q('insertOrderedList') }),
           sm('line-sp', 'linesp', '行距', { menu: 'linesp' })]
        ]},
        { col: [sm('indent-inc', 'indent-inc', '增加缩进'), sm('indent-dec', 'indent-dec', '减少缩进')] },
      ]},
      { label: '样式', items: [
        { col: [
          [sm('h1', 'doc', '标题 1'), sm('h2', 'doc', '标题 2')],
          [sm('h3', 'doc', '标题 3'), sm('p', 'doc', '正文')]
        ]},
      ]},
      { label: '编辑', items: [
        { col: [sm('select-all', 'check', '全选'), sm('read-mode', 'read', '阅读模式')] },
      ]},
    ];

    const insert = [
      { label: '插入', items: [
        lg('insert-image', 'image', '图片'),
        lg('insert-table', 'table', '表格'),
      ]},
      { label: '页面元素', items: [
        lg('insert-pagebreak', 'pagebreak', '分页符'),
        lg('insert-hr', 'al-justify', '水平线'),
      ]},
      { label: '文本', items: [
        lg('insert-date', 'date', '日期'),
        lg('insert-link', 'link', '链接'),
        lg('insert-symbol', 'function', '符号'),
      ]},
    ];

    const layout = [
      { label: '页面设置', items: [
        lg('margin-normal', 'margins', '页边距'),
        lg('orientation', 'orientation', '纸张方向'),
      ]},
      { label: '纸张', items: [
        lg('paper-a4', 'doc', 'A4'),
        lg('paper-letter', 'doc', 'Letter'),
      ]},
    ];

    const view = [
      { label: '显示', items: [
        lg('toggle-outline', 'doc', '大纲栏', { active: this.app.sideOpen }),
        lg('toggle-dividers', 'pagebreak', '分页线', { active: this.showDividers }),
        lg('read-mode', 'read', '阅读模式', { active: this.readOnly }),
      ]},
      { label: '显示比例', items: [
        lg('zoom-fit', 'fit', '适应宽度'),
        lg('zoom-100', 'zoom-in', '100%'),
      ]},
      { label: '窗口', items: [
        lg('fullscreen', 'fullscreen', '全屏'),
        lg('print', 'print', '打印/PDF'),
      ]},
    ];

    return {
      tabs: [
        { id: 'home', label: '开始', groups: home },
        { id: 'insert', label: '插入', groups: insert },
        { id: 'layout', label: '页面布局', groups: layout },
        { id: 'view', label: '视图', groups: view },
      ]
    };
  }

  /* ---------------- 命令 ---------------- */
  focusDoc() {
    if (this.destroyed || this.readOnly || document.activeElement === this.body) return;
    const selection = window.getSelection();
    const current = selection.rangeCount && selection.getRangeAt(0);
    const range = current && this.body.contains(current.commonAncestorContainer) ? current.cloneRange() : this.savedRange;
    this.body.focus({ preventScroll: true });
    if (range && this.body.contains(range.commonAncestorContainer)) {
      selection.removeAllRanges();
      selection.addRange(range);
    }
  }

  exec(id, arg) {
    const body = this.body;
    const passthrough = ['read-mode', 'zoom-fit', 'zoom-100', 'fullscreen', 'print', 'toggle-outline', 'toggle-dividers', 'select-all', 'copy'];
    if (this.readOnly && !passthrough.includes(id)) {
      toast('当前是阅读模式，点「视图 → 阅读模式」可继续编辑');
      return;
    }
    if (!passthrough.includes(id)) this.focusDoc();
    const sel = window.getSelection();
    if (!passthrough.includes(id) && (!sel.rangeCount || !body.contains(sel.getRangeAt(0).commonAncestorContainer))) {
      body.focus();
      const r = document.createRange();
      r.selectNodeContents(body);
      r.collapse(false);
      sel.removeAllRanges();
      sel.addRange(r);
    }
    try { document.execCommand('styleWithCSS', false, true); } catch (e) {}

    switch (id) {
      case 'paste': this.app.pasteIntoDoc(); return;
      case 'cut': document.execCommand('cut'); break;
      case 'copy': document.execCommand('copy'); return;
      case 'bold': document.execCommand('bold'); break;
      case 'italic': document.execCommand('italic'); break;
      case 'underline': document.execCommand('underline'); break;
      case 'strike': document.execCommand('strikeThrough'); break;
      case 'sup': document.execCommand('superscript'); break;
      case 'sub': document.execCommand('subscript'); break;
      case 'color': document.execCommand('foreColor', false, arg || '#e54646'); break;
      case 'hilite': document.execCommand('hiliteColor', false, arg || '#ffe58f'); break;
      case 'clear-format':
        document.execCommand('removeFormat');
        document.execCommand('formatBlock', false, '<p>');
        break;
      case 'font-inc': this.stepFontSize(1); return;
      case 'font-dec': this.stepFontSize(-1); return;
      case 'al-left': document.execCommand('justifyLeft'); break;
      case 'al-center': document.execCommand('justifyCenter'); break;
      case 'al-right': document.execCommand('justifyRight'); break;
      case 'al-justify': document.execCommand('justifyFull'); break;
      case 'bullets': document.execCommand('insertUnorderedList'); break;
      case 'numbering': document.execCommand('insertOrderedList'); break;
      case 'indent-inc': document.execCommand('indent'); break;
      case 'indent-dec': document.execCommand('outdent'); break;
      case 'h1': document.execCommand('formatBlock', false, '<h1>'); break;
      case 'h2': document.execCommand('formatBlock', false, '<h2>'); break;
      case 'h3': document.execCommand('formatBlock', false, '<h3>'); break;
      case 'p': document.execCommand('formatBlock', false, '<p>'); break;
      case 'select-all': sel.selectAllChildren(body); return;
      case 'insert-pagebreak': this.insertHTML('<span style="page-break-after:always;display:block;border-top:1px dashed #c9ced8" contenteditable="false"></span><p><br></p>'); break;
      case 'insert-hr': this.insertHTML('<hr/><p><br></p>'); break;
      case 'insert-date': this.insertHTML(new Date().toLocaleDateString('zh-CN')); break;
      case 'insert-link': this.insertLink(); return;
      case 'insert-symbol': this.insertSymbol(); return;
      case 'insert-table': this.insertTable(); return;
      case 'insert-image': this.pickImage(); return;
      case 'read-mode': this.toggleReadMode(); return;
      case 'toggle-outline': this.app.toggleSide(); return;
      case 'toggle-dividers': this.showDividers = !this.showDividers; this.updateDividers(); this.app.refreshRibbon(); return;
      case 'zoom-fit': this.app.setZoom('fit'); return;
      case 'zoom-100': this.app.setZoom(1); return;
      case 'fullscreen': this.app.toggleFullscreen(); return;
      case 'print': window.print(); return;
      case 'margin-normal': toast('导出 docx 时按 A4 + 2.54cm 页边距生成'); return;
      case 'orientation': toast('导出时按 A4 纵向生成，需要横向可在 WPS/Word 里一键切换'); return;
      case 'paper-a4':
      case 'paper-letter': toast('导出统一按 A4 纸张生成'); return;
      default:
        toast('暂不支持该操作');
        return;
    }
    this.afterEdit();
  }

  afterEdit() {
    if (this.destroyed || this.readOnly) return;
    this.markDirty();
    this.scheduleLayout();
    this.app.refreshRibbonState();
    this.app.refreshStatus();
  }

  insertHTML(html) {
    if (this.readOnly || this.destroyed || !html) return;
    document.execCommand('insertHTML', false, html);
  }

  stepFontSize(dir) {
    const sel = window.getSelection();
    let cur = 12;
    if (sel.rangeCount) {
      let node = sel.anchorNode;
      if (node && node.nodeType === 3) node = node.parentElement;
      if (node) cur = parseFloat(getComputedStyle(node).fontSize) || 16;
    }
    if (this.typingSize && sel.isCollapsed) cur = this.typingSize;
    const values = dir > 0 ? SIZE_LIST : [...SIZE_LIST].reverse();
    const next = values.find(value => dir * (value - cur) > 0);
    if (next) this.applyFontSize(next);
  }

  applyFontSize(px) {
    if (this.readOnly || this.destroyed || !SIZE_LIST.includes(px)) return;
    this.focusDoc();
    // Chromium 的字号命令只接受 1 至 7。选区为空时，等首个字符写入才有样式节点。
    const collapsed = window.getSelection().isCollapsed;
    this.typingSize = null;
    document.execCommand('styleWithCSS', false, true);
    document.execCommand('fontSize', false, '7');
    if (collapsed) {
      this.typingSize = px;
      return;
    }
    this.resolveFontSize(px);
    this.afterEdit();
  }

  resolveFontSize(px) {
    this.typingSize = null;
    const selection = window.getSelection();
    if (!selection.rangeCount) return;
    const range = selection.getRangeAt(0);
    for (const node of $$('span[style*="xxx-large"],font[size="7"]', this.body)) {
      if (!range.intersectsNode(node)) continue;
      node.removeAttribute('size');
      node.style.fontSize = px + 'px';
    }
  }

  setFontFamily(family) {
    if (this.readOnly || this.destroyed) return;
    this.focusDoc();
    document.execCommand('fontName', false, family);
    this.afterEdit();
  }

  setLineHeight(v) {
    if (this.readOnly || this.destroyed) return;
    this.focusDoc();
    this.blocksInSelection().forEach(b => { b.style.lineHeight = v; });
    this.afterEdit();
  }

  blocksInSelection() {
    const sel = window.getSelection();
    const out = [];
    if (!sel.rangeCount) return out;
    const range = sel.getRangeAt(0);
    Array.from(this.body.children).forEach(el => {
      if (range.intersectsNode(el)) out.push(el);
    });
    if (!out.length && sel.anchorNode) {
      let n = sel.anchorNode;
      while (n && n !== this.body) {
        if (n.parentElement === this.body) { if (n.nodeType === 1) out.push(n); break; }
        n = n.parentElement;
      }
    }
    return out;
  }

  insertLink() {
    openModal(`
      <h3>插入链接</h3>
      <p><input id="lkText" style="width:100%;height:30px;border:1px solid #d3d6dc;border-radius:5px;padding:0 8px" placeholder="显示文字" /></p>
      <p><input id="lkUrl" style="width:100%;height:30px;border:1px solid #d3d6dc;border-radius:5px;padding:0 8px" placeholder="https://" /></p>
      <div class="modal-foot"><button class="btn-line" data-close>取消</button><button class="btn-line primary" id="lkOk">插入</button></div>
    `, { onMount: (box) => {
      $('#lkOk', box).onclick = () => {
        const url = documentLink($('#lkUrl', box).value);
        if (!url) { toast('请输入 http、https 或 mailto 链接', 'warn'); return; }
        const label = $('#lkText', box).value || url;
        closeModal();
        this.focusDoc();
        this.insertHTML(`<a href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer" style="color:#1a56db;text-decoration:underline">${escapeHtml(label)}</a>`);
        this.afterEdit();
      };
    }});
  }

  insertSymbol() {
    const syms = ['©', '®', '™', '§', '¶', '°', '±', '×', '÷', '≈', '≠', '≤', '≥', '∞', '√', '∑', '→', '←', '↑', '↓', '★', '☆', '●', '○', '■', '□', '◆', '¥', '€', '£'];
    openModal(`<h3>插入符号</h3><div style="display:grid;grid-template-columns:repeat(10,1fr);gap:4px;margin:10px 0">
      ${syms.map(s => `<button class="btn-line" data-sym="${s}" style="height:30px;padding:0">${s}</button>`).join('')}
    </div><div class="modal-foot"><button class="btn-line" data-close>关闭</button></div>`,
    { onMount: (box) => {
      $$('[data-sym]', box).forEach(b => b.onclick = () => {
        closeModal(); this.focusDoc(); this.insertHTML(b.dataset.sym); this.afterEdit();
      });
    }});
  }

  insertTable() {
    openModal(`<h3>插入表格</h3>
      <p style="display:flex;gap:10px;align-items:center">行
        <input id="tbR" type="number" value="3" min="1" max="30" style="height:28px;width:70px;border:1px solid #d3d6dc;border-radius:5px;padding:0 6px">
        列
        <input id="tbC" type="number" value="3" min="1" max="12" style="height:28px;width:70px;border:1px solid #d3d6dc;border-radius:5px;padding:0 6px"></p>
      <div class="modal-foot"><button class="btn-line" data-close>取消</button><button class="btn-line primary" id="tbOk">插入</button></div>`,
    { onMount: (box) => {
      $('#tbOk', box).onclick = () => {
        const r = Math.max(1, Math.min(30, +$('#tbR', box).value || 3));
        const c = Math.max(1, Math.min(12, +$('#tbC', box).value || 3));
        let html = '<table><tbody>';
        for (let i = 0; i < r; i++) {
          html += '<tr>';
          for (let j = 0; j < c; j++) html += '<td><br></td>';
          html += '</tr>';
        }
        html += '</tbody></table><p><br></p>';
        closeModal(); this.focusDoc(); this.insertHTML(html); this.afterEdit();
      };
    }});
  }

  pickImage() {
    const input = document.createElement('input');
    input.type = 'file';
    input.accept = 'image/*';
    input.onchange = () => this.insertImages(Array.from(input.files));
    input.click();
  }

  toggleReadMode() {
    this.readOnly = !this.readOnly;
    this.body.contentEditable = String(!this.readOnly);
    this.page.classList.toggle('doc-readonly', this.readOnly);
    toast(this.readOnly ? '已进入阅读模式（不可编辑）' : '已退出阅读模式，可以继续编辑');
    this.app.refreshRibbon();
  }

  async insertImages(files) {
    if (!files.length || this.readOnly || this.destroyed) return;
    try {
      const markup = [];
      for (const file of files) {
        const src = await readAsDataURL(file);
        if (this.destroyed || this.readOnly) return;
        if (!IMAGE_DATA.test(src)) throw new Error('请先转换为 PNG 或 JPEG 格式');
        const image = new Image();
        image.src = src;
        await image.decode();
        markup.push(`<img src="${escapeHtml(src)}" style="max-width:100%" />`);
      }
      if (this.destroyed || this.readOnly) return;
      this.focusDoc();
      this.insertHTML(markup.join(''));
      this.afterEdit();
    } catch (error) {
      if (!this.destroyed) toast('无法插入图片，' + (error.message || '请检查图片格式'), 'warn');
    }
  }

  pasteText(value, isHtml) {
    if (this.readOnly || this.destroyed || !value) return;
    this.focusDoc();
    if (isHtml) this.insertHTML(cleanDocumentHtml(value));
    else document.execCommand('insertText', false, value);
    this.afterEdit();
  }

  async pasteFromClipboard() {
    if (this.readOnly || this.destroyed) return;
    try {
      const items = await navigator.clipboard.read();
      for (const type of ['text/html', 'image/png', 'text/plain']) {
        const item = items.find(i => i.types.includes(type));
        if (!item) continue;
        const data = await item.getType(type);
        if (type === 'image/png') return this.insertImages([data]);
        return this.pasteText(await data.text(), type === 'text/html');
      }
      if (!this.destroyed) toast('剪贴板中没有可粘贴的文字或图片', 'warn');
    } catch {
      if (!this.destroyed) toast('无法读取剪贴板，请使用 Ctrl+V', 'warn');
    }
  }

  handlePaste(e) {
    const cd = e.clipboardData;
    if (!cd) return;
    const imgs = Array.from(cd.files || []).filter(file => file.type.startsWith('image/'));
    const html = cd.getData('text/html');
    // Office 复制表格时常同时附带位图，应优先保留可编辑的行列。
    if (imgs.length && !cd.getData('text/plain').trim()) {
      e.preventDefault();
      this.insertImages(imgs);
      return;
    }
    if (html) {
      e.preventDefault();
      this.pasteText(html, true);
    }
  }

  /* ---------------- 保存 / 导出 ---------------- */
  async save({ as = false } = {}) {
    const title = baseName(this.app.getFileName()) || '未命名文档';
    const blob = await buildDocx(this.body, { title });
    const name = safeName(title, 'docx');
    return downloadBlob(blob, name, { saveAs: as });
  }

  async exportAs(ext) {
    const title = baseName(this.app.getFileName()) || '未命名文档';
    if (ext === 'txt') {
      return downloadBlob(new Blob([docToText(this.body)], { type: 'text/plain;charset=utf-8' }), safeName(title, 'txt'), { saveAs: true });
    } else if (ext === 'html') {
      const html = `<!doctype html><html><head><meta charset="utf-8"><title>${escapeHtml(title)}</title>
<style>body{max-width:800px;margin:40px auto;font-family:"Microsoft YaHei";line-height:1.8;font-size:15px}
table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 8px}img{max-width:100%}</style></head>
<body>${cleanDocumentHtml(this.body.innerHTML)}</body></html>`;
      return downloadBlob(new Blob([html], { type: 'text/html;charset=utf-8' }), safeName(title, 'html'), { saveAs: true });
    } else if (ext === 'pdf') {
      window.print();
    }
  }

  /* ---------------- 状态 ---------------- */
  status() {
    const text = (this.body.innerText || '').replace(/\s/g, '');
    return [
      `约 ${this.pages} 页`,
      `字数 ${text.length}`,
      `段落 ${this.body.children.length}`,
      this.readOnly ? '阅读模式' : '编辑中'
    ];
  }

  setZoom(z) {
    this.zoom = z;
    this.page.style.zoom = z;
  }

  zoomToFit() {
    const avail = this.app.stage.clientWidth - 60;
    return Math.min(1.6, Math.max(0.35, avail / 794));
  }
}

const IMAGE_DATA = /^data:image\/(?:png|jpeg|jpg|gif|bmp|webp|avif|x-icon|vnd\.microsoft\.icon);base64,/i;
const DOC_TAGS = new Set('p div h1 h2 h3 h4 h5 h6 span font strong b i em s strike u del ins mark sup sub a br hr blockquote pre code ul ol li table caption thead tbody tfoot tr th td img figure figcaption'.split(' '));
const DOC_STYLES = 'color background-color font-family font-size font-style font-weight text-decoration-line text-align text-indent line-height vertical-align margin-left white-space break-after'.split(' ');

function documentLink(value) {
  try {
    const url = new URL(value);
    return ['http:', 'https:', 'mailto:'].includes(url.protocol) ? url.href : '';
  } catch { return ''; }
}

// 使用惰性模板，在正文加载、粘贴及导出 HTML 时统一保留排版和内嵌图片。
// 文档内的链接只有用户点击后才打开，外部图片不自动联网加载。
function cleanDocumentHtml(html) {
  const tpl = document.createElement('template');
  tpl.innerHTML = html;
  for (const el of tpl.content.querySelectorAll('script,style,template,meta,link,iframe,object,embed,svg,math,head')) el.remove();
  for (const el of tpl.content.querySelectorAll('*')) {
    if (!DOC_TAGS.has(el.localName)) {
      el.replaceWith(...el.childNodes);
      continue;
    }
    const attrs = {};
    if (el.localName === 'a') {
      const href = documentLink(el.getAttribute('href'));
      if (href) Object.assign(attrs, { href, rel: 'noopener noreferrer', target: '_blank' });
    } else if (el.localName === 'img') {
      const src = el.getAttribute('src') || '';
      if (!IMAGE_DATA.test(src)) {
        el.replaceWith(document.createTextNode(el.alt || '［图片未嵌入］'));
        continue;
      }
      Object.assign(attrs, { src, alt: el.alt });
    } else if (el.localName === 'td' || el.localName === 'th') {
      if (el.colSpan > 1) attrs.colspan = el.colSpan;
      if (el.rowSpan !== 1) attrs.rowspan = el.rowSpan;
    } else if (el.localName === 'ol' && el.start !== 1) {
      attrs.start = el.start;
    }
    const styles = [];
    if (el.hasAttribute('style')) {
      for (const key of DOC_STYLES) {
        const value = el.style.getPropertyValue(key);
        if (value && !/url\(|var\(|[;{}]/i.test(value)) styles.push(key + ':' + value);
      }
    }
    if (styles.length) attrs.style = styles.join(';');
    for (const name of el.getAttributeNames()) el.removeAttribute(name);
    for (const [name, value] of Object.entries(attrs)) el.setAttribute(name, value);
  }
  return tpl.innerHTML;
}
