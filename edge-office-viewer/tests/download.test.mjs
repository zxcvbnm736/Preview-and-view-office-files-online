// node --test tests/download.test.mjs
// 使用内存里的浏览器事件和计时器，覆盖真实测试中难以稳定复现的竞态。
import { test } from 'node:test';
import assert from 'node:assert/strict';
import vm from 'node:vm';
import { readFileSync } from 'node:fs';
import { setImmediate as nextTurn } from 'node:timers/promises';

const worker = readFileSync(new URL('../extension/background.js', import.meta.url), 'utf8');
const viewer = 'chrome-extension://demo/viewer/viewer.html';

function event() {
  const handlers = [];
  return {
    addListener(fn) { handlers.push(fn); },
    fire(...args) { for (const fn of handlers) fn(...args); }
  };
}

function browser() {
  const tabs = [];
  const menus = [];
  const cancelled = [];
  const timers = new Set();
  const items = new Map();
  const chrome = {
    action: { onClicked: event() },
    contextMenus: {
      onClicked: event(),
      removeAll(done) { menus.length = 0; done(); },
      create(menu) { menus.push(menu.id); }
    },
    runtime: {
      getURL: path => 'chrome-extension://demo/' + path,
      id: 'demo', onInstalled: event(), onMessage: event()
    },
    tabs: {
      onRemoved: event(),
      async create({ url }) {
        const tab = { id: tabs.length + 10, url };
        tabs.push(tab);
        return tab;
      }
    },
    storage: { local: { get: async defaults => defaults } },
    downloads: {
      onCreated: event(), onChanged: event(), onErased: event(),
      search: async ({ id }) => [items.get(id)],
      cancel: async id => cancelled.push(id)
    }
  };
  vm.runInNewContext(worker, {
    chrome, URL, URLSearchParams, console: { warn() {} },
    setTimeout(fn) { timers.add(fn); return fn; },
    clearTimeout(fn) { timers.delete(fn); }
  });
  function create(fields = {}) {
    const item = { id: 1, url: 'https://example.test/data.xlsx', state: 'in_progress', ...fields };
    items.set(item.id, item);
    chrome.downloads.onCreated.fire(item);
    return item;
  }
  function result(ok = true, sender = {}, downloadId = 1) {
    return new Promise(resolve => {
      chrome.runtime.onMessage.fire(
        { type: 'preview-result', downloadId, ok },
        { id: 'demo', tab: tabs[0], frameId: 0, url: viewer, ...sender },
        reply => resolve(reply.cancelled)
      );
    });
  }
  return { chrome, tabs, menus, timers, create, result, cancelled };
}

test('后台加载不重复注册菜单，安装后工具栏和图片 OCR 入口可用', async () => {
  const { chrome, tabs, menus } = browser();
  assert.deepEqual(menus, []);
  chrome.runtime.onInstalled.fire();
  assert.equal(new Set(menus).size, 5);
  chrome.action.onClicked.fire();
  const srcUrl = 'https://example.test/%E6%B5%8B%23.png?width=12&height=12';
  chrome.contextMenus.onClicked.fire({ menuItemId: 'oov-ocr-image', srcUrl });
  await nextTurn();
  assert.equal(tabs[0].url, viewer);
  const params = new URL(tabs[1].url).searchParams;
  assert.equal(params.get('name'), '测#.png');
  assert.equal(params.get('src'), srcUrl);
  assert.equal(params.get('action'), 'ocr');
  assert.equal(params.has('downloadId'), false);
  chrome.contextMenus.onClicked.fire({ menuItemId: 'oov-open-image', srcUrl: 'data:image/png;base64,abc' });
  assert.equal(new URL(tabs[2].url).searchParams.get('name'), '');
});

test('附件名在开关读完前到达，多次变更只打开一个预览页', async () => {
  const { chrome, tabs, create, result, cancelled } = browser();
  const finalUrl = 'https://example.test/get?id=9';
  create({ filename: '', finalUrl });
  const update = { id: 1, filename: { current: 'C:\\下载\\报告.DOCX' } };
  chrome.downloads.onChanged.fire(update);
  chrome.downloads.onChanged.fire(update);
  await nextTurn();
  chrome.downloads.onChanged.fire(update);
  assert.equal(tabs.length, 1);
  const params = new URL(tabs[0].url).searchParams;
  assert.equal(params.get('src'), finalUrl);
  assert.equal(params.get('name'), '报告.DOCX');
  assert.equal(params.get('downloadId'), '1');
  assert.deepEqual(cancelled, []);
  assert.equal(await result(), true);
  assert.equal(await result(), false);
  assert.deepEqual(cancelled, [1]);
});

test('小文件完成和文件名同一事件送达，仍预览且不删除原件和记录', async () => {
  const { chrome, tabs, create, result, cancelled } = browser();
  const calls = [];
  chrome.downloads.removeFile = id => calls.push(id);
  chrome.downloads.erase = q => calls.push(q.id);
  const item = create({ url: 'https://example.test/get?id=1' });
  item.state = 'complete';
  chrome.downloads.onChanged.fire({ id: 1, filename: { current: '表.csv' }, state: { current: 'complete' } });
  await nextTurn();
  assert.equal(tabs.length, 1);
  assert.equal(await result(), false);
  assert.deepEqual([calls, cancelled], [[], []]);
});

test('文件名晚到且明确为非 Office 格式时，以浏览器文件名为准', async () => {
  const { chrome, tabs, create } = browser();
  create();
  chrome.downloads.onChanged.fire({ id: 1, filename: { current: '归档.zip' } });
  await nextTurn();
  assert.equal(tabs.length, 0);

  create({ id: 2, filename: '12345', url: 'https://example.test/%E6%B5%8B.xlsx?download=1' });
  await nextTurn();
  assert.equal(new URL(tabs[0].url).searchParams.get('name'), '测.xlsx');
});

test('忽略扩展导出、非网络文件、用户暂停或已中断的任务', async () => {
  const { tabs, create } = browser();
  const cases = [
    { byExtensionId: 'another' }, { url: 'blob:https://example.test/data.xlsx' },
    { url: 'file:///a.docx' }, { url: 'data:text/csv,1.csv' }, { paused: true },
    { state: 'interrupted' }, { filename: 'reports.zip' }, { danger: 'uncommon' }
  ];
  cases.forEach((item, id) => create({ ...item, id }));
  await nextTurn();
  assert.equal(tabs.length, 0);
});

test('开关关闭、读取设置失败或标签页未能创建，保留原下载', async () => {
  for (const mode of ['off', 'readError', 'tabError']) {
    const { chrome, create, tabs, cancelled, timers } = browser();
    const fail = async () => { throw new Error('unavailable'); };
    if (mode === 'off') chrome.storage.local.get = async () => ({ interceptDownloads: false });
    if (mode === 'readError') chrome.storage.local.get = fail;
    if (mode === 'tabError') chrome.tabs.create = fail;
    create();
    await nextTurn();
    assert.deepEqual([tabs.length, cancelled.length, timers.size], [0, 0, 0]);
  }
});

test('错误的标签页或子框架不能确认另一个附件', async () => {
  const { tabs, create, result, cancelled } = browser();
  create();
  create({ id: 2, url: 'https://example.test/other.tsv' });
  await nextTurn();
  assert.equal(await result(true, { tab: tabs[1] }), false);
  assert.equal(await result(true, { frameId: 2 }), false);
  assert.equal(await result(true, { url: 'chrome-extension://demo/other.html' }), false);
  assert.equal(await result(true, { tab: tabs[1] }, 2), true);
  assert.equal(await result(), true);
  assert.deepEqual(cancelled, [2, 1]);
});

test('预览失败、超时、关闭标签页或用户取消时，不再处理后续回执', async () => {
  for (const mode of ['failed', 'timeout', 'closed', 'interrupted', 'erased']) {
    const { chrome, tabs, create, result, cancelled, timers } = browser();
    create();
    await nextTurn();
    if (mode === 'failed') assert.equal(await result(false), false);
    if (mode === 'timeout') for (const expire of timers) expire();
    if (mode === 'closed') chrome.tabs.onRemoved.fire(tabs[0].id);
    if (mode === 'interrupted') chrome.downloads.onChanged.fire({ id: 1, state: { current: 'interrupted' } });
    if (mode === 'erased') chrome.downloads.onErased.fire(1);
    assert.equal(await result(), false, mode);
    assert.deepEqual(cancelled, []);
    assert.equal(timers.size, 0);
  }
});

test('预览期间关闭开关、暂停下载、地址改变或状态查询报错时不取消', async () => {
  for (const mode of ['off', 'paused', 'changed', 'searchError']) {
    const { chrome, create, result, cancelled } = browser();
    const item = create();
    await nextTurn();
    if (mode === 'off') chrome.storage.local.get = async () => ({ interceptDownloads: false });
    if (mode === 'paused') item.paused = true;
    if (mode === 'changed') item.finalUrl = 'https://example.test/other.xlsx';
    if (mode === 'searchError') chrome.downloads.search = async () => { throw new Error('missing'); };
    assert.equal(await result(), false);
    assert.deepEqual(cancelled, []);
  }
});
