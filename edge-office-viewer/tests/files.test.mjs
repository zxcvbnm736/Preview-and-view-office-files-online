import test from 'node:test';
import assert from 'node:assert/strict';
import { allowedSource, attachmentName, describeFile, extensionForMime } from '../extension/viewer/attachments.js';
import { safeName } from '../extension/viewer/common.js';
import { waitForDownload, downloadBlob } from '../extension/viewer/download.js';

test('中文附件名、分号、路径、无效百分号和备用 MIME', () => {
  const cd = 'attachment; filename="report.xlsx"; filename*=UTF-8\'zh-CN\'%E6%B8%85%E5%8D%95.xlsx';
  assert.equal(attachmentName(cd), '清单.xlsx');
  assert.equal(attachmentName('ATTACHMENT; FILENAME="folder/研发;100%.xlsx"'), '研发;100%.xlsx');
  assert.equal(extensionForMime('Text/Tab-Separated-Values; charset=utf-8'), 'tsv');
  assert.equal(extensionForMime('image/jpeg'), 'jpg');
  assert.equal(safeName('Aux', 'xlsx'), '_Aux.xlsx');
  assert.equal(safeName('华东/华南:一组', 'docx'), '华东_华南_一组.docx');
  assert.equal(allowedSource('blob:https://example.org/tmp'), false);
});

test('文件内容校验识别伪装的登录页、空文件、旧 DOC 和无后缀图片', async () => {
  const read = (data, name, type) => describeFile(new File([data], name, { type }));
  await assert.rejects(read('\ufeff <!doctype html><title>登录</title>', '清单.csv'), /网页/);
  assert.equal((await read('PK-010,电极', '备件.csv')).name, '备件.csv');
  await assert.rejects(read('', '清单.xlsx'), /为空/);
  await assert.rejects(read('abc', '旧格式.doc'), /另存为/);
  await assert.rejects(read('abc', '清单.xlsx'), /不符/);
  assert.equal((await read(Uint8Array.of(137, 80, 78, 71), 'download.php')).name, 'download.png');
  assert.equal((await read('甲\t乙', '下载', 'text/tab-separated-values')).name, '下载.tsv');
});

function event() {
  const listeners = new Set();
  return {
    listeners, addListener: fn => listeners.add(fn), removeListener: fn => listeners.delete(fn),
    fire: arg => { for (const fn of listeners) fn(arg); }
  };
}

test('保存前已完成、异步取消、记录移除和超时都能正确释放下载监听', async () => {
  const api = { onChanged: event(), onErased: event(), search: async () => [{ state: 'complete' }] };
  assert.equal(await waitForDownload(api, 1), true);
  api.search = async () => [{ state: 'in_progress' }];
  const stopped = waitForDownload(api, 2);
  api.onChanged.fire({ id: 3, state: { current: 'complete' } });
  api.onChanged.fire({ id: 2, state: { current: 'interrupted' }, error: { current: 'USER_CANCELED' } });
  await assert.rejects(stopped, { name: 'AbortError' });
  const erased = waitForDownload(api, 4);
  api.onErased.fire(4);
  await assert.rejects(erased, /移除/);
  await assert.rejects(waitForDownload(api, 5, 10), /暂未确认/);
  assert.equal(api.onChanged.listeners.size + api.onErased.listeners.size, 0);
});

test('另存为被拒绝时不触发第二次下载', async () => {
  let count = 0;
  globalThis.chrome = { downloads: { async download(options) {
    count++;
    assert.equal(options.saveAs, true);
    throw new Error('取消');
  } } };
  try {
    await assert.rejects(downloadBlob(new Blob(['1,2']), '示例.csv', { saveAs: true }), /取消/);
    assert.equal(count, 1);
  } finally { delete globalThis.chrome; }
});
