/* Office 预览器 · Manifest V3 后台入口 */

const VIEWER = chrome.runtime.getURL('viewer/viewer.html');
const OFFICE_NAME = /\.(docx|docm|xlsx|xlsm|xls|csv|tsv)$/i;
const PREVIEW_TIMEOUT = 90_000;

function fileName(path) {
  let name = String(path || '').split(/[\\/]/).pop();
  try { name = decodeURIComponent(name); } catch { /* 文件名可能包含普通百分号 */ }
  return name.split(/[\\/]/).pop() || '';
}

function urlName(src) {
  if (/^(?:blob|data):/i.test(src)) return ''; // 避免把图片内容当成文件名。
  try { return fileName(new URL(src).pathname); } catch { return ''; }
}

function attachmentName(path, url) {
  const name = fileName(path);
  if (!name) return urlName(url);
  // 下载管理器有时将文件名替换为不带扩展名的编号。
  if (!name.includes('.')) {
    const hint = urlName(url);
    if (OFFICE_NAME.test(hint)) return hint;
  }
  return name;
}

function openViewer(params = {}) {
  const query = new URLSearchParams(params).toString();
  return chrome.tabs.create({ url: query ? VIEWER + '?' + query : VIEWER });
}

// 菜单由浏览器保存。只在安装或升级时重建，不在每次后台唤醒时重复注册。
chrome.runtime.onInstalled.addListener(() => {
  chrome.contextMenus.removeAll(() => {
    if (chrome.runtime.lastError) {
      console.warn('[Office 预览器] 未能更新右键菜单');
      return;
    }
    const menus = [
      { id: 'oov-open-link', title: '用 Office 预览器打开此文件', contexts: ['link'] },
      { id: 'oov-open-image', title: '用 Office 预览器查看此图片', contexts: ['image'] },
      { id: 'oov-ocr-image', title: '提取此图片中的文字 (OCR)', contexts: ['image'] },
      { id: 'oov-sep', type: 'separator', contexts: ['image'] },
      { id: 'oov-open-blank', title: '打开 Office 预览器', contexts: ['image', 'link', 'selection', 'page'] }
    ];
    for (const menu of menus) chrome.contextMenus.create(menu);
  });
});

function openFromMenu(params) {
  openViewer(params).catch(() => console.warn('[Office 预览器] 无法打开预览标签页'));
}

chrome.action.onClicked.addListener(() => openFromMenu());
chrome.contextMenus.onClicked.addListener(({ menuItemId, linkUrl, srcUrl }) => {
  if (menuItemId === 'oov-open-blank') return openFromMenu();
  if (menuItemId === 'oov-open-link' && linkUrl) {
    openFromMenu({ src: linkUrl, name: urlName(linkUrl) });
  } else if (srcUrl && (menuItemId === 'oov-open-image' || menuItemId === 'oov-ocr-image')) {
    const params = { src: srcUrl, name: urlName(srcUrl), mode: 'image' };
    if (menuItemId === 'oov-ocr-image') params.action = 'ocr';
    openFromMenu(params);
  }
});

/* 下载即预览
 * 浏览器在预览期间继续下载。只有预览页成功打开同一附件，才尝试取消尚未完成的下载。
 * 预览失败、超时、关闭标签页或后台休眠都不会使原下载中断。已保存的文件和记录一律保留。
 */
const pending = new Map();

function forget(job) {
  if (pending.get(job.id) !== job) return;
  clearTimeout(job.timer);
  pending.delete(job.id);
}

async function interceptEnabled() {
  const settings = await chrome.storage.local.get({ interceptDownloads: true });
  return settings.interceptDownloads === true;
}

function eligible(item) {
  return item && !item.byExtensionId && !item.paused && item.state !== 'interrupted'
    && (!item.danger || item.danger === 'safe')
    && /^https?:\/\//i.test(item.finalUrl || item.url || '');
}

async function tryPreview(job) {
  if (job.started || !OFFICE_NAME.test(job.name)) return;
  job.started = true; // 在首次 await 前占位，防止同一下载收到多个文件名事件时重复开页。
  try {
    if (!await interceptEnabled()) return forget(job);
    if (pending.get(job.id) !== job) return;
    const tab = await openViewer({ src: job.url, name: job.name, downloadId: job.id });
    job.tabId = tab.id;
  } catch {
    forget(job);
    console.warn('[Office 预览器] 自动预览未启动，保留原下载');
  }
}

chrome.downloads.onCreated.addListener(item => {
  if (!eligible(item) || pending.has(item.id)) return;
  const url = item.finalUrl || item.url;
  const name = attachmentName(item.filename, url);
  if (item.filename && !OFFICE_NAME.test(name)) return;

  // OA 下载地址可能没有扩展名。先同步登记，再等待 filename 或读取开关。
  const job = { id: item.id, url, name, started: false, tabId: null };
  pending.set(job.id, job);
  job.timer = setTimeout(() => forget(job), PREVIEW_TIMEOUT);
  void tryPreview(job);
});

chrome.downloads.onChanged.addListener(delta => {
  const job = pending.get(delta.id);
  if (!job) return;
  const danger = delta.danger?.current;
  if (delta.state?.current === 'interrupted' || delta.paused?.current || (danger && danger !== 'safe')) {
    return forget(job);
  }
  if (!delta.filename?.current) return;
  const name = attachmentName(delta.filename.current, job.url);
  if (!OFFICE_NAME.test(name)) return forget(job);
  job.name = name;
  void tryPreview(job);
});

chrome.downloads.onErased.addListener(id => {
  const job = pending.get(id);
  if (job) forget(job);
});

chrome.tabs.onRemoved.addListener(tabId => {
  for (const job of pending.values()) {
    if (job.tabId === tabId) forget(job);
  }
});

async function cancelIfActive(job) {
  // 用户可能在渲染过程中关闭开关、暂停下载，或文件已经完整落盘。
  if (!await interceptEnabled()) return false;
  const [item] = await chrome.downloads.search({ id: job.id });
  if (!eligible(item) || item.state !== 'in_progress' || (item.finalUrl || item.url) !== job.url) return false;
  if (item.filename && !OFFICE_NAME.test(attachmentName(item.filename, job.url))) return false;
  await chrome.downloads.cancel(job.id);
  return true;
}

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type !== 'preview-result') return;
  const job = pending.get(message.downloadId);
  if (!job || job.tabId == null || sender.tab?.id !== job.tabId || sender.frameId !== 0
      || sender.id !== chrome.runtime.id || sender.url?.split(/[?#]/)[0] !== VIEWER) {
    sendResponse({ cancelled: false });
    return;
  }
  forget(job); // 只处理本次预览的第一条结果，其他标签页的消息不影响它。
  if (message.ok !== true) {
    sendResponse({ cancelled: false });
    return;
  }
  cancelIfActive(job).then(
    cancelled => sendResponse({ cancelled }),
    () => sendResponse({ cancelled: false })
  );
  return true; // 保留异步回执通道，兼容较早的 Chromium 版本。
});
