// 真正由 Edge 创建下载，检查预览页、下载状态和磁盘副本。
// 本地 HTTP 服务用随机端口。所有文件均写入本次测试独占的临时目录。
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import { setTimeout as delay } from 'node:timers/promises';
import { fixture, launchViewer } from './browser.mjs';

test('Edge 附件下载与预览回执', { timeout: 140_000 }, async t => {
  const office = await launchViewer();
  const { context, page, url } = office;
  const temp = path.resolve(os.tmpdir());
  const dir = await mkdtemp(path.join(temp, 'office-download-'));
  const xlsx = await readFile(fixture('sample.xlsx'));
  const docx = await readFile(fixture('sample.docx'));
  const fastReady = Promise.withResolvers();
  const files = {
    '/fast': { name: 'fast.docx', data: docx, requests: 0 },
    '/slow': { name: 'slow.xlsx', data: xlsx, requests: 0, hold: true },
    '/expired': { name: 'expired.xlsx', data: xlsx, requests: 0, hold: true },
    '/off': { name: 'off.xlsx', data: xlsx, requests: 0 }
  };
  const server = createServer(async (req, res) => {
    if (req.url === '/') {
      res.setHeader('Content-Type', 'text/html');
      res.end(Object.keys(files).map(key => '<a href="' + key + '">' + key + '</a>').join(' '));
      return;
    }
    const file = files[req.url];
    if (!file || ++file.requests > 2) return res.writeHead(404).end();
    const firstRequest = file.requests === 1;
    if (!firstRequest && req.url === '/expired') return res.writeHead(403).end();
    if (!firstRequest && req.url === '/fast') await fastReady.promise;
    res.writeHead(200, {
      'Content-Type': 'application/octet-stream',
      'Content-Length': file.data.length,
      'Content-Disposition': 'attachment; filename="' + file.name + '"',
      'Cache-Control': 'no-store'
    });
    if (firstRequest && file.hold) {
      // 暂扣尾部，确保收到预览回执时，原下载仍处于进行中。
      res.write(file.data.subarray(0, 4096));
      file.finish = () => res.end(file.data.subarray(4096));
    } else {
      res.end(file.data);
    }
  });
  t.after(async () => {
    fastReady.resolve();
    server.close();
    server.closeAllConnections();
    await office.close();
    if (path.dirname(dir) === temp && path.basename(dir).startsWith('office-download-')) {
      await rm(dir, { recursive: true, force: true, maxRetries: 3 });
    }
  });
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  const base = 'http://127.0.0.1:' + server.address().port;
  const source = await context.newPage();
  // Playwright 默认用无扩展名的随机串落盘。这里使用 Edge 正常的附件命名方式。
  const cdp = await context.newCDPSession(source);
  await cdp.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: dir });
  await source.goto(base);
  await page.evaluate(() => {
    window.previewResults = [];
    chrome.runtime.onMessage.addListener(message => {
      if (message.type === 'preview-result') window.previewResults.push(message);
    });
  });

  const click = route => source.locator('a[href="' + route + '"]').click();
  const viewers = () => context.pages().filter(p => p !== page && p.url().startsWith(url));
  async function waitForDownload(route, state) {
    const deadline = Date.now() + 20_000;
    while (Date.now() < deadline) {
      const [item] = await page.evaluate(url => chrome.downloads.search({ url }), base + route);
      if (item?.state === state) return item;
      await delay(100);
    }
    assert.fail(route + ' 未进入预期下载状态 ' + state);
  }
  async function expectPreview(downloadId, ok) {
    const result = await page.waitForFunction(
      id => window.previewResults.find(msg => msg.downloadId === id),
      downloadId, { polling: 100, timeout: 25_000 }
    );
    assert.equal((await result.jsonValue()).ok, ok);
    const tabs = viewers();
    assert.equal(tabs.length, 1, '同一附件只能打开一个预览页');
    return tabs[0];
  }

  await t.test('快速完成的 Word 附件可以预览，保留已落盘的原文件及记录', async () => {
    await click('/fast');
    const item = await waitForDownload('/fast', 'complete');
    fastReady.resolve();
    const viewer = await expectPreview(item.id, true);
    assert.ok(await viewer.locator('.doc-body h1').count());
    assert.equal((await waitForDownload('/fast', 'complete')).id, item.id);
    assert.deepEqual(await readFile(path.join(dir, files['/fast'].name)), docx);
    await viewer.close();
  });

  await t.test('慢速表格在渲染成功后取消仍进行中的下载', async () => {
    await click('/slow');
    const item = await waitForDownload('/slow', 'interrupted');
    const viewer = await expectPreview(item.id, true);
    assert.ok(await viewer.locator('td.cell').count());
    assert.equal(item.error, 'USER_CANCELED');
    await viewer.close();
  });

  await t.test('附件链接二次读取返回 403，保留首次请求且不循环下载', async () => {
    await click('/expired');
    const item = await waitForDownload('/expired', 'in_progress');
    const viewer = await expectPreview(item.id, false);
    files['/expired'].finish();
    await waitForDownload('/expired', 'complete');
    assert.deepEqual(await readFile(path.join(dir, files['/expired'].name)), xlsx);
    assert.equal(files['/expired'].requests, 2);
    await viewer.close();
  });

  await t.test('关闭开关后仅原生下载，不创建预览页', async () => {
    await page.evaluate(() => chrome.storage.local.set({ interceptDownloads: false }));
    await click('/off');
    await waitForDownload('/off', 'complete');
    assert.deepEqual(await readFile(path.join(dir, files['/off'].name)), xlsx);
    assert.equal(files['/off'].requests, 1);
    assert.equal(viewers().length, 0);
    assert.deepEqual(office.errors, []);
  });
});
