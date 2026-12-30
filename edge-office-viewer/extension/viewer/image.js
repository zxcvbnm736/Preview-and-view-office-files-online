/* 图片预览 / 编辑 / OCR */

import { $, toast, downloadBlob, safeName, baseName, fmtBytes, extOf, copyText, clamp, escapeHtml } from './common.js';

const LIB = (p) => chrome.runtime.getURL(p);
const MAX_PIXELS = 40_000_000;
const OCR_TIMEOUT_MS = 120_000;
const OCR_STATES = {
  'loading tesseract core': '加载识别内核…',
  'initializing tesseract': '初始化识别引擎…',
  'loading language traineddata': '加载语言包…',
  'initializing api': '准备识别…',
  'recognizing text': '正在识别文字…'
};

async function terminateWorker(worker) {
  // 已停止的 Worker 可能拒绝重复终止，释放不应阻塞切换文件。
  try { await worker?.terminate(); } catch { /* 已释放 */ }
}

function encodeImage(canvas, mime) {
  return new Promise((resolve, reject) => {
    canvas.toBlob(blob => {
      if (blob && blob.type === mime) resolve(blob);
      else reject(new Error('无法生成图片，请降低分辨率后重试'));
    }, mime, 0.94);
  });
}

export class ImageEditor {
  constructor(app) {
    this.app = app;
    this.kind = 'image';
    this.name = '未命名图片';
    this.zoom = 1;
    this.fitMode = true;
    this.rot = 0;
    this.flipH = false;
    this.flipV = false;
    this.brightness = 100;
    this.contrast = 100;
    this.grayscale = 0;
    this.worker = null;
    this.workerLang = '';
    this.ocrBusy = false;
    this._ocrLang = 'chi_sim+eng';
    this.ocrEdited = false;
    this.ocrStatus = '识别结果可直接编辑，Ctrl+C 复制。';
    this.ocrProgress = 0;
    this.destroyed = false;
    this.ocrText = '';
  }

  mount() {
    const stage = this.app.stage;
    stage.className = 'stage image';
    stage.innerHTML = `<div class="img-canvas-wrap" id="imgWrap"><canvas id="imgCanvas"></canvas></div>`;
    this.wrap = $('#imgWrap', stage);
    this.canvas = $('#imgCanvas', stage);
    this.ctx = this.canvas.getContext('2d');
    if (!this.ctx) throw new Error('浏览器无法创建图片画布，请关闭部分标签页后重试');
    // 展开侧栏也会改变画布宽度，不只窗口缩放会触发自适应。
    this.observer = new ResizeObserver(() => {
      if (!this.destroyed && this.img && this.fitMode) this.applyZoom();
    });
    this.observer.observe(this.wrap);
    this.wrap.addEventListener('wheel', (e) => {
      if (!e.ctrlKey && !e.metaKey) return;
      e.preventDefault();
      this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
    }, { passive: false });
  }

  destroy() {
    this.destroyed = true;
    this.observer?.disconnect();
    this.cancelOCR();
    this.releaseWorker();
    if (this.loadingImage) this.loadingImage.src = '';
    this.img = null;
    if (this.canvas) this.canvas.width = this.canvas.height = 0;
  }

  async load(file, name) {
    this.name = name || file.name;
    this.size = file.size;
    this.mime = file.type || 'image/' + (extOf(this.name) || 'png');
    const url = URL.createObjectURL(file);
    try {
      await this.loadFromUrl(url);
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  async loadFromUrl(url) {
    const image = this.loadingImage = new Image();
    try {
      await new Promise((resolve, reject) => {
        image.onload = resolve;
        image.onerror = () => reject(new Error('无法读取图片，文件可能损坏或格式不受支持'));
        image.src = url;
      });
    } finally {
      this.loadingImage = null;
    }
    if (this.destroyed) return;
    const { naturalWidth: width, naturalHeight: height } = image;
    if (!width || !height || width > 32767 || height > 32767 || width * height > MAX_PIXELS) {
      throw new Error('图片尺寸超出本地编辑范围，请先缩小到 4000 万像素以内，单边不超过 32767 像素');
    }
    this.img = image;
    this.zoom = 1;
    this.fitMode = true;
    this.redraw();
  }

  updateImage() {
    if (!this.img || this.destroyed) return;
    if (this.ocrBusy) this.cancelOCR();
    this.redraw();
    this.app.setDirty(true);
    if (this.app.sideOpen) this.app.renderSide();
  }

  redraw() {
    const img = this.img;
    if (!img) return;
    const swap = this.rot % 180 !== 0;
    const w = swap ? img.naturalHeight : img.naturalWidth;
    const h = swap ? img.naturalWidth : img.naturalHeight;
    // 先缩小再放大，避免旋转长图时中间态分配过大的方形画布。
    if (this.canvas.width !== w || this.canvas.height !== h) {
      this.canvas.width = 0;
      this.canvas.height = h;
      this.canvas.width = w;
    }
    const ctx = this.ctx;
    ctx.save();
    ctx.clearRect(0, 0, w, h);
    ctx.translate(w / 2, h / 2);
    ctx.scale(this.flipH ? -1 : 1, this.flipV ? -1 : 1);
    ctx.rotate(this.rot * Math.PI / 180);
    const f = [];
    if (this.brightness !== 100) f.push(`brightness(${this.brightness}%)`);
    if (this.contrast !== 100) f.push(`contrast(${this.contrast}%)`);
    if (this.grayscale) f.push(`grayscale(${this.grayscale}%)`);
    ctx.filter = f.length ? f.join(' ') : 'none';
    ctx.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
    ctx.restore();
    this.applyZoom();
  }

  applyZoom() {
    if (!this.canvas || !this.wrap) return;
    if (this.fitMode) {
      const availW = this.wrap.clientWidth - 52;
      const availH = this.wrap.clientHeight - 52;
      this.zoom = Math.min(1, Math.min(availW / this.canvas.width, availH / this.canvas.height)) || 1;
      if (!isFinite(this.zoom) || this.zoom <= 0) this.zoom = 1;
    }
    this.canvas.style.width = Math.max(1, Math.round(this.canvas.width * this.zoom)) + 'px';
    this.canvas.style.height = Math.max(1, Math.round(this.canvas.height * this.zoom)) + 'px';
    const zoom = this.app.panelEl?.querySelector('#imageZoom');
    if (zoom) zoom.textContent = Math.round(this.zoom * 100) + '%';
    this.app.refreshStatus();
  }

  setZoom(z) {
    this.fitMode = false;
    this.zoom = clamp(z, 0.05, 8);
    this.applyZoom();
  }

  /* ---------------- 功能区 ---------------- */
  ribbon() {
    const lg = (id, ic, label, opt = {}) => ({ id, icon: ic, label, size: 'lg', ...opt });
    const sm = (id, ic, label, opt = {}) => ({ id, icon: ic, label, size: 'sm', ...opt });

    const home = [
      { label: '剪贴板', items: [
        lg('copy-image', 'copy', '复制图片'),
        lg('save', 'save', '另存为图片'),
      ]},
      { label: '图片', items: [
        lg('rotate-l', 'rotate-l', '左旋转'),
        lg('rotate-r', 'rotate-r', '右旋转'),
        lg('flip-h', 'flip-h', '水平翻转'),
        lg('flip-v', 'flip-v', '垂直翻转'),
        lg('reset', 'reset', '重置'),
      ]},
      { label: '调整', items: [
        lg('panel-adjust', 'brightness', '亮度对比度'),
        lg('gray', 'contrast', '黑白', { active: this.grayscale > 0 }),
      ]},
    ];

    const text = [
      { label: '识别', items: [
        lg('ocr', 'ocr', '提取文字'),
        lg('ocr-panel', 'read', '文字面板'),
      ]},
      { label: '语言', items: [
        { combo: `<select class="rb-select" id="ocrLang" aria-label="识别语言" ${this.ocrBusy ? 'disabled' : ''} style="width:150px">
          <option value="chi_sim+eng" ${this.ocrLang === 'chi_sim+eng' ? 'selected' : ''}>中文 + 英文</option>
          <option value="chi_sim" ${this.ocrLang === 'chi_sim' ? 'selected' : ''}>仅中文</option>
          <option value="eng" ${this.ocrLang === 'eng' ? 'selected' : ''}>仅英文</option>
        </select>` },
        { col: [sm('ocr-copy', 'copy', '复制全文'), sm('ocr-export', 'download', '导出 TXT')] },
      ]},
    ];

    const view = [
      { label: '显示比例', items: [
        lg('zoom-fit', 'fit', '适应窗口'),
        lg('zoom-100', 'zoom-in', '100%'),
        lg('zoom-in', 'zoom-in', '放大'),
        lg('zoom-out', 'zoom-out', '缩小'),
      ]},
      { label: '窗口', items: [
        lg('fullscreen', 'fullscreen', '全屏'),
        lg('print', 'print', '打印'),
      ]},
    ];

    return {
      tabs: [
        { id: 'home', label: '开始', groups: home },
        { id: 'text', label: '文字识别', groups: text },
        { id: 'view', label: '视图', groups: view },
      ]
    };
  }

  exec(id) {
    switch (id) {
      case 'rotate-l':
      case 'rotate-r':
        this.rot = (this.rot + (id === 'rotate-r' ? 90 : 270)) % 360;
        // 水平/垂直翻转相对于用户看到的方向，旋转后交换两个轴。
        [this.flipH, this.flipV] = [this.flipV, this.flipH];
        this.updateImage();
        break;
      case 'flip-h': this.flipH = !this.flipH; this.updateImage(); break;
      case 'flip-v': this.flipV = !this.flipV; this.updateImage(); break;
      case 'reset':
        this.rot = 0; this.flipH = false; this.flipV = false;
        this.brightness = 100; this.contrast = 100; this.grayscale = 0;
        this.fitMode = true; this.updateImage(); this.app.refreshRibbon(); this.app.renderPanel();
        break;
      case 'gray':
        this.grayscale = this.grayscale ? 0 : 100;
        this.updateImage(); this.app.refreshRibbon(); this.app.renderPanel();
        break;
      case 'panel-adjust': this.app.openPanel('adjust'); break;
      case 'ocr-panel': this.app.openPanel('ocr'); break;
      case 'ocr': this.runOCR(); break;
      case 'ocr-copy': this.copyAll(); break;
      case 'ocr-export': this.exportText(); break;
      case 'copy-image': this.copyImage(); break;
      case 'save': this.app.saveAs(); break;
      case 'zoom-fit': this.fitMode = true; this.applyZoom(); break;
      case 'zoom-100': this.setZoom(1); break;
      case 'zoom-in': this.setZoom(this.zoom * 1.25); break;
      case 'zoom-out': this.setZoom(this.zoom / 1.25); break;
      case 'fullscreen': this.app.toggleFullscreen(); break;
      case 'print': window.print(); break;
      default: toast('暂不支持该操作');
    }
  }

  /* ---------------- 面板 ---------------- */
  panel(kind) {
    const info = `
      <div class="panel-title">图片信息</div>
      <div class="kv"><span>文件名</span><b title="${escapeHtml(this.name)}">${escapeHtml(this.name.length > 16 ? this.name.slice(0, 14) + '…' : this.name)}</b></div>
      <div class="kv"><span>像素尺寸</span><b>${this.img ? this.img.naturalWidth + ' × ' + this.img.naturalHeight : '-'}</b></div>
      <div class="kv"><span>文件大小</span><b>${fmtBytes(this.size)}</b></div>
      <div class="kv"><span>显示比例</span><b id="imageZoom">${Math.round(this.zoom * 100)}%</b></div>`;

    if (kind === 'adjust') {
      return { title: '图片调整', html: `${info}
        <div class="panel-title">调整</div>
        <div class="panel-row"><label>亮度</label><input type="range" id="pvB" min="20" max="200" value="${this.brightness}" /><b id="pvBv" style="width:30px;text-align:right">${this.brightness}</b></div>
        <div class="panel-row"><label>对比度</label><input type="range" id="pvC" min="20" max="200" value="${this.contrast}" /><b id="pvCv" style="width:30px;text-align:right">${this.contrast}</b></div>
        <div class="panel-row"><label>黑白</label><input type="checkbox" id="pvG" ${this.grayscale ? 'checked' : ''} style="accent-color:#2f6bff" /></div>
        <div class="btn-row" style="margin-top:12px">
          <button class="btn-line" id="pvReset">恢复默认</button>
          <button class="btn-line primary" id="pvSave">保存为新图片</button>
        </div>` };
    }

    return { title: '文字识别 (OCR)', html: `${info}
      <div class="panel-title">识别设置</div>
      <div class="panel-row"><label>语言</label>
        <select class="rb-select" id="pvLang" aria-label="识别语言" style="flex:1">
          <option value="chi_sim+eng" ${this.ocrLang === 'chi_sim+eng' ? 'selected' : ''}>中文 + 英文</option>
          <option value="chi_sim" ${this.ocrLang === 'chi_sim' ? 'selected' : ''}>仅中文</option>
          <option value="eng" ${this.ocrLang === 'eng' ? 'selected' : ''}>仅英文</option>
        </select>
      </div>
      <div class="btn-row" style="margin-top:8px">
        <button class="btn-line primary" id="pvOcr">开始识别</button>
        <button class="btn-line" id="pvCopy">复制全文</button>
      </div>
      <div class="ocr-progress"><i id="pvBar"></i></div>
      <div class="panel-row" style="margin:2px 0 6px;color:#8a919c;font-size:11.5px" id="pvStatus" role="status"></div>
      <textarea class="ocr-text" id="pvText" aria-label="识别结果" placeholder="识别出的文字会出现在这里，可以直接修改后复制。"></textarea>
      <div class="btn-row" style="margin-top:8px">
        <button class="btn-line" id="pvExport">导出 TXT</button>
        <button class="btn-line" id="pvClear">清空</button>
      </div>` };
  }

  bindPanel(kind, box) {
    if (kind === 'adjust') {
      const b = $('#pvB', box), c = $('#pvC', box), g = $('#pvG', box);
      const upd = () => {
        this.brightness = +b.value; this.contrast = +c.value;
        this.grayscale = g.checked ? 100 : 0;
        $('#pvBv', box).textContent = b.value;
        $('#pvCv', box).textContent = c.value;
        this.updateImage();
        this.app.refreshRibbonState();
      };
      b.oninput = upd; c.oninput = upd; g.onchange = upd;
      $('#pvReset', box).onclick = () => {
        this.brightness = 100; this.contrast = 100; this.grayscale = 0;
        b.value = 100; c.value = 100; g.checked = false;
        $('#pvBv', box).textContent = '100';
        $('#pvCv', box).textContent = '100';
        this.updateImage();
        this.app.refreshRibbonState();
      };
      $('#pvSave', box).onclick = () => this.app.saveAs();
      return;
    }
    const result = $('#pvText', box);
    result.value = this.ocrText;
    result.oninput = () => {
      this.ocrText = result.value;
      this.ocrEdited = !!result.value;
      this.app.refreshStatus();
    };
    $('#pvLang', box).onchange = e => { this.ocrLang = e.target.value; };
    $('#pvOcr', box).onclick = () => this.ocrBusy ? this.cancelOCR() : this.runOCR();
    $('#pvCopy', box).onclick = () => this.copyAll();
    $('#pvExport', box).onclick = () => this.exportText();
    $('#pvClear', box).onclick = () => {
      this.ocrText = result.value = '';
      this.ocrEdited = false;
      this.setProgress(0, '已清空识别结果');
      this.app.refreshStatus();
    };
    this.syncOCRPanel();
  }

  /* ---------------- OCR ---------------- */
  get ocrLang() { return this._ocrLang; }

  set ocrLang(lang) {
    if (!this.ocrBusy && ['chi_sim+eng', 'chi_sim', 'eng'].includes(lang)) {
      this._ocrLang = lang;
    }
    this.syncOCRPanel();
  }

  // 面板可能在识别过程中被关闭或重建。进度与文本归属于当前编辑器。
  syncOCRPanel() {
    if (this.destroyed) return;
    const box = this.app.panelEl;
    for (const select of [$('#ocrLang', this.app.ribbonEl), $('#pvLang', box)]) {
      if (select) {
        select.disabled = this.ocrBusy;
        select.value = this.ocrLang;
      }
    }
    const button = $('#pvOcr', box);
    if (!button) return;
    button.textContent = this.ocrBusy ? '取消识别' : this.ocrText ? '重新识别' : '开始识别';
    $('#pvClear', box).disabled = this.ocrBusy;
    $('#pvText', box).readOnly = this.ocrBusy;
    $('#pvStatus', box).textContent = this.ocrStatus;
    $('#pvBar', box).style.width = Math.round(this.ocrProgress * 100) + '%';
  }

  setProgress(progress, text) {
    this.ocrProgress = progress;
    this.ocrStatus = text;
    this.syncOCRPanel();
  }

  releaseWorker() {
    const worker = this.worker;
    this.worker = null;
    this.workerLang = '';
    this.workerToken = null;
    return terminateWorker(worker);
  }

  cancelOCR() {
    this.ocrJob?.reject(new DOMException('已取消识别', 'AbortError'));
  }

  async ensureWorker(job) {
    if (this.worker && this.workerLang === this.ocrLang) return this.worker;
    if (typeof Tesseract === 'undefined') throw new Error('OCR 组件未加载');
    if (this.worker) await this.releaseWorker();
    if (this.destroyed || this.ocrJob !== job) return null;
    const lang = this.ocrLang;
    const token = this.workerToken = Symbol();
    const worker = await Tesseract.createWorker(lang, 1, {
      workerPath: LIB('libs/worker.min.js'),
      corePath: LIB('libs'),
      langPath: LIB('lang'),
      gzip: false,
      workerBlobURL: false,
      cacheMethod: 'none',
      logger: ({ status, progress }) => {
        if (this.workerToken !== token || !this.ocrJob || this.destroyed) return;
        const p = clamp(Number(progress) || 0, 0, 1);
        const fraction = status === 'recognizing text' ? 0.25 + p * 0.74 : 0.02 + p * 0.2;
        this.setProgress(Math.max(this.ocrProgress, fraction), OCR_STATES[status] || '正在准备识别…');
      },
      errorHandler: error => {
        if (this.workerToken === token) this.ocrJob?.reject(new Error(String(error)));
      }
    });
    // 如果初始化完成前已切换文件或取消，不允许迟到的 Worker 留在页面中。
    if (this.destroyed || this.ocrJob !== job) {
      await terminateWorker(worker);
      return null;
    }
    this.worker = worker;
    this.workerLang = lang;
    return worker;
  }

  async runOCR() {
    if (this.ocrBusy || !this.img || this.destroyed) return;
    if (this.ocrEdited && this.ocrText && !confirm('重新识别将替换已修改的文字，是否继续？')) return;
    this.ocrBusy = true;
    this.app.openPanel('ocr');
    this.setProgress(0.02, '正在加载识别引擎…');
    const job = this.ocrJob = {};
    const stop = new Promise((_, reject) => { job.reject = reject; });
    const timeout = setTimeout(() => job.reject(new Error('识别超时，请缩小图片后重试')), OCR_TIMEOUT_MS);
    try {
      const worker = await Promise.race([this.ensureWorker(job), stop]);
      if (!worker || this.destroyed) return;
      this.setProgress(0.25, '正在识别文字…');
      const { data } = await Promise.race([worker.recognize(this.canvas), stop]);
      if (this.destroyed) return;
      this.ocrText = (data.text || '').trim();
      this.ocrEdited = false;
      const ta = $('#pvText', this.app.panelEl);
      if (ta) ta.value = this.ocrText;
      this.setProgress(1, this.ocrText ? `识别完成，共 ${this.ocrText.replace(/\s/g, '').length} 字` : '没有识别到文字，请尝试切换语言或换一张清晰的图片');
      toast(this.ocrText ? '识别完成，可复制文字' : '没有识别到文字', this.ocrText ? 'ok' : 'warn');
    } catch (error) {
      this.releaseWorker();
      if (this.destroyed) return;
      if (error?.name === 'AbortError') this.setProgress(0, '已取消识别');
      else {
        this.setProgress(0, '识别失败，' + (error?.message || String(error)));
        toast('识别失败，请切换语言或稍后重试', 'err');
      }
    } finally {
      clearTimeout(timeout);
      this.ocrBusy = false;
      this.ocrJob = null;
      if (!this.destroyed) {
        this.syncOCRPanel();
        this.app.refreshStatus();
      }
    }
  }

  getOcrText() { return this.ocrText; }

  async copyAll() {
    const txt = this.getOcrText();
    if (!txt.trim()) { toast('还没有识别结果', 'warn'); return; }
    const ok = await copyText(txt);
    toast(ok ? '文字已复制到剪贴板' : '复制失败，请手动选择复制', ok ? 'ok' : 'err');
  }

  async exportText() {
    const txt = this.getOcrText();
    if (!txt.trim()) { toast('还没有识别结果', 'warn'); return; }
    try {
      const saved = await downloadBlob(new Blob([txt], { type: 'text/plain;charset=utf-8' }), safeName(baseName(this.name) + '-文字', 'txt'));
      if (saved && this.ocrText === txt) this.ocrEdited = false;
      if (!this.destroyed) toast(saved ? '已导出 TXT' : '已发起下载，请查看下载列表', saved ? 'ok' : '');
    } catch (error) {
      if (!this.destroyed && error?.name !== 'AbortError') toast('导出文字失败，请重试', 'err');
    }
  }

  async copyImage() {
    try {
      const blob = await encodeImage(this.canvas, 'image/png');
      if (this.destroyed) return;
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
      toast('图片已复制到剪贴板', 'ok');
    } catch (e) {
      toast('浏览器不允许复制图片，可改用「另存为图片」', 'warn');
    }
  }

  /* ---------------- 保存 ---------------- */
  async save({ as = false, ext = extOf(this.name) } = {}) {
    const jpeg = ext === 'jpg' || ext === 'jpeg';
    let canvas = this.canvas;
    // JPEG 不支持透明通道，将透明背景合成为与预览一致的白色。
    if (jpeg) {
      const target = document.createElement('canvas');
      target.width = canvas.width;
      target.height = canvas.height;
      const ctx = target.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, target.width, target.height);
      ctx.drawImage(canvas, 0, 0);
      canvas = target;
    }
    const name = safeName(baseName(this.name) + '-编辑', jpeg ? 'jpg' : 'png');
    const blob = await encodeImage(canvas, jpeg ? 'image/jpeg' : 'image/png');
    return downloadBlob(blob, name, { saveAs: as });
  }

  async exportAs(ext) {
    if (ext === 'pdf') { window.print(); return; }
    return this.save({ as: true, ext });
  }

  /* ---------------- 状态 ---------------- */
  status() {
    return [
      `${this.canvas.width} × ${this.canvas.height} px`,
      `${Math.round(this.zoom * 100)}%`,
      fmtBytes(this.size),
      this.ocrText ? `识别 ${this.ocrText.replace(/\s/g, '').length} 字` : '未识别'
    ];
  }

  side() {
    return {
      title: '图片',
      html: `
        <div class="side-item">尺寸 ${this.img ? this.img.naturalWidth + '×' + this.img.naturalHeight : '-'}</div>
        <div class="side-item">大小 ${fmtBytes(this.size)}</div>
        <div class="side-item">旋转 ${this.rot}°${this.flipH ? ' · 水平翻转' : ''}${this.flipV ? ' · 垂直翻转' : ''}</div>
        <div class="side-empty" style="margin-top:8px">提示：在网页上右键图片 → 「提取此图片中的文字」可直接跳到识别。</div>`
    };
  }

  onSideClick() {}
}
