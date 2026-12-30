import { test, before, after, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { launchViewer, fixture } from './browser.mjs';

let browser, page;
before(async () => {
  browser = await launchViewer();
  page = browser.page;
  page.setDefaultTimeout(12000);
});
beforeEach(async () => {
  page.on('dialog', approve);
  await page.evaluate(() => window.__app.closeFile());
  page.off('dialog', approve);
  await page.setViewportSize({ width: 1366, height: 840 });
});
after(async () => {
  await browser?.close();
  if (browser) assert.deepEqual(browser.errors, []);
});

const approve = d => d.accept();
const open = async name => {
  await page.setInputFiles('#filePicker', fixture(name));
  await page.waitForFunction(n => !window.__app.pending && window.__app.fileName === n, name);
};

test('新建、打开、关闭均保护未保存正文，损坏或拒绝打开时原工作区仍可编辑', async () => {
  await page.click('#newDoc');
  await page.keyboard.insertText('待保存正文');
  const bad = await page.evaluate(async () => {
    const app = window.__app;
    const editor = app.editor;
    const ok = await app.openFile(new File(['PK损坏的包'], '破损.docx'));
    return [ok, editor === app.editor, app.dirty, app.editor.body.innerText];
  });
  assert.deepEqual(bad, [false, true, true, '待保存正文']);
  let prompts = 0;
  const decline = dialog => { prompts++; return dialog.dismiss(); };
  page.on('dialog', decline);
  try {
    await page.evaluate(async () => {
      const app = window.__app;
      app.newBlank('sheet');
      await app.openFile(new File(['设备,数量\n泵,2'], '清单.csv'));
      app.closeFile();
    });
    assert.equal(prompts, 3);
    assert.equal(await page.locator('#docBody').innerText(), '待保存正文');
    assert.equal(await page.locator('#dirtyDot').isVisible(), true);
  } finally { page.off('dialog', decline); }
});

test('两次打开顺序颠倒或主动取消时，先发请求不会覆盖当前文件', async () => {
  const result = await page.evaluate(async () => {
    const app = window.__app;
    let ready;
    function delayed() {
      const file = new File(['第一份'], '旧.csv');
      const original = file.slice.bind(file);
      file.slice = (...args) => ({
        arrayBuffer: () => new Promise(resolve => { ready = () => resolve(original(...args).arrayBuffer()); })
      });
      return app.openFile(file);
    }
    const first = delayed();
    const next = await app.openFile(new File(['第二份'], '新.csv'));
    ready();
    const old = await first;
    const pending = delayed();
    app.cancelLoading();
    ready();
    return [next, old, await pending, app.fileName, app.editor.displayOf(0, 0), !app.pending];
  });
  assert.deepEqual(result, [true, false, false, '新.csv', '第二份', true]);
});

test('保存取消、保存中继续输入、重复点击及跨文件回调均不误清除新修改', async () => {
  const result = await page.evaluate(async () => {
    const app = window.__app;
    const original = window.confirm;
    window.confirm = () => true;
    try {
      app.newBlank('doc');
      app.setDirty(true);
      app.editor.save = async () => { throw new DOMException('取消', 'AbortError'); };
      const cancelled = await app.exportFile('docx');
      const kept = app.dirty;
      let finish;
      app.editor.save = () => new Promise(r => { finish = r; });
      const first = app.save();
      const second = await app.save();
      app.setDirty(true);
      finish(true);
      await first;
      const late = app.dirty;
      const last = app.save();
      app.newBlank('sheet');
      app.editor.setCellValue(0, 0, '不能被覆盖');
      finish(true);
      await last;
      return [cancelled, kept, second, late, app.dirty, app.kind];
    } finally { window.confirm = original; }
  });
  assert.deepEqual(result, [false, true, false, true, true, 'sheet']);
});

test('通过 Edge 实际保存 DOCX 和 XLSX，核对中文名、磁盘内容和重新打开的结果', async () => {
  const root = path.resolve(tmpdir());
  const dir = await mkdtemp(path.join(root, 'viewer-export-'));
  const cdp = await browser.context.newCDPSession(page);
  try {
    await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: dir });
    await page.click('#newDoc');
    await page.keyboard.insertText('复核完成');
    await page.locator('#fileTitle').fill('工作记录.docx');
    await page.locator('#fileTitle').press('Control+s');
    await page.waitForFunction(() => !window.__app.saving && !window.__app.dirty);
    const name = path.join(dir, '工作记录.docx');
    assert.equal((await readFile(name)).subarray(0, 2).toString(), 'PK');
    await page.setInputFiles('#filePicker', name);
    await page.waitForFunction(() => !window.__app.pending);
    assert.match(await page.locator('#docBody').innerText(), /复核完成/);

    await open('sample.xlsx');
    await page.click('td.cell[data-r="1"][data-c="1"]');
    await page.fill('#fxInput', '35.5');
    await page.locator('#fxInput').press('Control+s');
    await page.waitForFunction(() => !window.__app.saving && !window.__app.dirty);
    await page.evaluate(() => window.__app.closeFile());
    await page.setInputFiles('#filePicker', path.join(dir, 'sample.xlsx'));
    await page.waitForFunction(() => window.__app.kind === 'sheet');
    assert.equal(await page.locator('td.cell[data-r="1"][data-c="1"]').textContent(), '35.5');
    assert.equal(await page.locator('td.cell[data-r="1"][data-c="4"]').textContent(), '37.95');
  } finally {
    await cdp.send('Browser.setDownloadBehavior', { behavior: 'default' });
    await cdp.detach();
    if (path.dirname(dir) === root && path.basename(dir).startsWith('viewer-export-')) {
      await rm(dir, { recursive: true, force: true, maxRetries: 3 });
    }
  }
});

test('接管开关跨标签同步，手工校对的 OCR 文字在关闭时受保护', async () => {
  const other = await browser.context.newPage();
  try {
    await other.goto(browser.url);
    await other.waitForSelector('#btnIntercept[aria-pressed="true"]');
    await page.click('#btnIntercept');
    await other.waitForSelector('#btnIntercept[aria-pressed="false"]');
    await other.click('#btnIntercept');
    await page.waitForSelector('#btnIntercept[aria-pressed="true"]');
  } finally { await other.close(); }
  await open('ocr_sample.png');
  await page.evaluate(() => window.__app.openPanel('ocr'));
  await page.fill('#pvText', '已校对');
  page.once('dialog', dialog => dialog.dismiss());
  await page.evaluate(() => window.__app.closeFile());
  assert.equal(await page.inputValue('#pvText'), '已校对');
});

test('窄屏和短窗口下入口可用，右侧工具可滚动到达，放大图片可见左边缘', async () => {
  for (const width of [360, 520, 700, 943, 1440]) {
    await page.setViewportSize({ width, height: 510 });
    const fits = await page.evaluate(() => {
      const bar = document.querySelector('.titlebar');
      return bar.scrollWidth <= bar.clientWidth && bar.scrollHeight <= bar.clientHeight
        && document.querySelector('.welcome-logo').getBoundingClientRect().top >= 0;
    });
    assert.ok(fits, '宽度 ' + width);
  }
  await page.setViewportSize({ width: 520, height: 540 });
  await open('sample.docx');
  assert.ok(await page.locator('#docPage').evaluate(el => el.getBoundingClientRect().width <= innerWidth));
  await page.locator('#ribbon').evaluate(el => { el.scrollLeft = el.scrollWidth; });
  await page.waitForFunction(() => !document.querySelector('#ribbon').classList.contains('overflowing'));
  await open('ocr_sample.png');
  await page.evaluate(() => window.__app.setZoom(2));
  assert.ok(await page.locator('#imgCanvas').evaluate(c => c.getBoundingClientRect().left >= 0));
});
