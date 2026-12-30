/* 公共工具 */

export const $ = (sel, root = document) => root.querySelector(sel);
export const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

export function icon(id, cls = '') {
  return `<svg class="ic ${cls}"><use href="#i-${id}"/></svg>`;
}

export function escapeHtml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

export function fmtBytes(n) {
  if (!n && n !== 0) return '';
  if (n < 1024) return n + ' B';
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
  return (n / 1024 / 1024).toFixed(2) + ' MB';
}

export function extOf(name) {
  const m = /\.([a-z0-9]+)$/i.exec(name || '');
  return m ? m[1].toLowerCase() : '';
}

export function baseName(name) {
  return String(name || '').replace(/\.[a-z0-9]+$/i, '');
}

export function debounce(fn, ms = 150) {
  let t = null;
  function debounced(...args) {
    clearTimeout(t);
    t = setTimeout(() => fn.apply(this, args), ms);
  }
  debounced.cancel = () => clearTimeout(t);
  return debounced;
}

export function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }

/* ---------- 提示 ---------- */
export function toast(msg, type = '', ms = 2200) {
  const wrap = $('#toastWrap');
  if (!wrap) return;
  const el = document.createElement('div');
  el.className = 'toast ' + type;
  el.textContent = msg;
  wrap.appendChild(el);
  setTimeout(() => {
    el.style.transition = 'opacity .25s';
    el.style.opacity = '0';
    setTimeout(() => el.remove(), 260);
  }, ms);
}

/* ---------- 弹窗 ---------- */
export function openModal(html, { onMount } = {}) {
  const mask = $('#modalMask');
  const box = $('#modalBox');
  box.innerHTML = html;
  mask.hidden = false;
  $$('[data-close]', box).forEach(b => b.addEventListener('click', closeModal));
  mask.onclick = (e) => { if (e.target === mask) closeModal(); };
  if (onMount) onMount(box);
  return box;
}
export function closeModal() {
  const mask = $('#modalMask');
  if (mask) mask.hidden = true;
}

export { downloadBlob } from './download.js';

/* ---------- 文件读取 ---------- */
export function readAsArrayBuffer(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = () => rej(r.error);
    r.readAsArrayBuffer(file);
  });
}
export function readAsDataURL(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = () => rej(r.error);
    r.readAsDataURL(file);
  });
}
export function readAsText(file) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result);
    r.onerror = () => rej(r.error);
    r.readAsText(file);
  });
}

/* ---------- 剪贴板 ---------- */
export async function copyText(text) {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch (e) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    let ok = false;
    try { ok = document.execCommand('copy'); } catch (err) { ok = false; }
    ta.remove();
    return ok;
  }
}

/* ---------- 文件类型判定 ---------- */
export const DOC_EXT = ['docx', 'docm', 'doc'];
export const SHEET_EXT = ['xlsx', 'xlsm', 'xls', 'csv', 'tsv'];
export const IMAGE_EXT = ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp', 'avif', 'ico'];

export function detectKind(name, mime = '') {
  const ext = extOf(name);
  mime = (mime || '').toLowerCase();
  if (DOC_EXT.includes(ext)) return 'doc';
  if (SHEET_EXT.includes(ext)) return 'sheet';
  if (IMAGE_EXT.includes(ext)) return 'image';
  if (mime.startsWith('image/')) return 'image';
  if (/wordprocessingml|msword/.test(mime)) return 'doc';
  if (/spreadsheetml|ms-excel|csv|tab-separated-values/.test(mime)) return 'sheet';
  return null;
}

/* 生成安全文件名 */
export function safeName(name, defExt) {
  let n = String(name || '').replace(/[\x00-\x1f\\/:*?"<>|]+/g, '_').trim().replace(/[. ]+$/, '') || '未命名';
  if (/^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(n)) n = '_' + n;
  n = Array.from(n).slice(0, 120).join('');
  if (defExt && !new RegExp('\\.' + defExt + '$', 'i').test(n)) n += '.' + defExt;
  return n;
}
