// node --test tests/media.test.mjs
// 独立浏览器配置，样本文件和 OCR 语言包均从本地加载。
import { test, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { launchViewer, fixture } from './browser.mjs';

let viewer;
let page;
before(async () => {
  viewer = await launchViewer();
  page = viewer.page;
  page.on('dialog', dialog => dialog.accept());
  await viewer.context.setOffline(true);
});
after(async () => {
  await viewer?.close();
  if (viewer) assert.deepEqual(viewer.errors, [], '浏览器出现未处理异常');
});

async function open(name) {
  if (await page.evaluate(() => !!window.__app.editor)) {
    await page.evaluate(() => window.__app.closeFile());
  }
  await page.setInputFiles('#filePicker', fixture(name));
  await page.waitForFunction(expected => {
    const editor = window.__app.editor;
    return editor?.name === expected && !!(editor.img || editor.body?.querySelector('h1'));
  }, name, { timeout: 15000 });
}

test('Word 正文立即记录修改，阅读模式禁止编辑，字号切换保留选区', async () => {
  await open('sample.docx');
  assert.match(await page.locator('#docBody h1').first().innerText(), /文档预览示例/);
  assert.equal(await page.locator('#docBody table tr').count(), 4);
  await page.evaluate(() => {
    const editor = window.__app.editor;
    editor.focusDoc();
    const paragraph = editor.body.querySelector('p');
    getSelection().collapse(paragraph, paragraph.childNodes.length);
  });
  await page.keyboard.insertText('记录修改');
  assert.equal(await page.evaluate(() => window.__app.dirty), true);
  assert.match(await page.locator('#docBody p').first().innerText(), /记录修改/);
  const result = await page.evaluate(() => {
    const editor = window.__app.editor;
    const paragraph = editor.body.querySelector('p');
    getSelection().selectAllChildren(paragraph);
    editor.applyFontSize(20);
    const size = getComputedStyle(paragraph.firstElementChild).fontSize;
    editor.toggleReadMode();
    const before = editor.body.innerHTML;
    editor.applyFontSize(28);
    editor.pasteText('不应写入', false);
    return [size, editor.body.isContentEditable, editor.body.innerHTML === before];
  });
  assert.deepEqual(result, ['20px', false, true]);
});

test('新建空白文档先选字号再输入，改字号时仍保留原选区', async () => {
  await page.evaluate(() => window.__app.newBlank('doc'));
  await page.selectOption('#fcSize', '20');
  await page.keyboard.type('ABC');
  const size = () => page.evaluate(() => getComputedStyle(getSelection().anchorNode.parentElement).fontSize);
  assert.equal(await size(), '20px');
  await page.evaluate(() => window.__app.editor.exec('select-all'));
  await page.selectOption('#fcSize', '24');
  assert.equal(await page.evaluate(() => getSelection().toString()), 'ABC');
  await page.keyboard.type('ZH');
  assert.equal(await page.locator('#docBody').innerText(), 'ZH');
  assert.equal(await size(), '24px');
});

test('DOCX 导出重读保留图片、跨行跨列合并和链接，XML 保留分页符和指定行距', async () => {
  await open('sample.docx');
  const result = await page.evaluate(async () => {
    const { buildDocx } = await import('./docx-writer.js');
    const editor = window.__app.editor;
    const paragraph = editor.body.querySelector('p');
    editor.focusDoc();
    getSelection().collapse(paragraph, paragraph.childNodes.length);
    editor.setLineHeight(1.5);
    editor.exec('insert-pagebreak');
    editor.pasteText('<p><a href="https://example.org/?a=1&amp;b=2">详情</a></p>'
      + '<table><tr><td rowspan="2" colspan="2">合并</td><td>甲</td></tr><tr><td>乙</td></tr></table>', true);
    const blob = await buildDocx(editor.body, { title: '复测 & 记录' });
    const zip = await JSZip.loadAsync(blob);
    const xml = await zip.file('word/document.xml').async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const converted = await mammoth.convertToHtml({ arrayBuffer: await blob.arrayBuffer() });
    const template = document.createElement('template');
    template.innerHTML = converted.value;
    return {
      valid: !doc.querySelector('parsererror'),
      pageBreak: xml.includes('w:br w:type="page"'),
      lineSpacing: xml.includes('w:line="360" w:lineRule="auto"'),
      imageCount: template.content.querySelectorAll('img').length,
      merge: template.content.querySelector('td[colspan="2"][rowspan="2"]')?.textContent,
      link: template.content.querySelector('a')?.getAttribute('href')
    };
  });
  assert.deepEqual(result, {
    valid: true, pageBreak: true, lineSpacing: true, imageCount: 1,
    merge: '合并', link: 'https://example.org/?a=1&b=2'
  });
});

test('图片旋转后按当前视角翻转，重置恢复原图，编码失败有明确反馈', async () => {
  await open('ocr_sample.png');
  const result = await page.evaluate(async () => {
    const editor = window.__app.editor;
    const { canvas } = editor;
    const before = canvas.toDataURL();
    const initialWidth = canvas.width;
    const initialHeight = canvas.height;
    editor.exec('rotate-r');
    editor.exec('flip-h');
    const sizeOk = canvas.width === initialHeight && canvas.height === initialWidth;
    const changed = window.__app.dirty;
    editor.exec('reset');
    const restored = canvas.toDataURL() === before;
    const encode = canvas.toBlob;
    const formats = [];
    const failures = [];
    const prototype = HTMLCanvasElement.prototype;
    try {
      prototype.toBlob = function (callback, type) { formats.push(type); callback(null); };
      for (const ext of ['png', 'jpg']) {
        try { await editor.exportAs(ext); } catch (error) { failures.push(error.message); }
      }
    } finally { prototype.toBlob = encode; }
    return { sizeOk, changed, restored, formats, failures };
  });
  assert.equal(result.sizeOk && result.changed && result.restored, true);
  assert.deepEqual(result.formats, ['image/png', 'image/jpeg']);
  assert.equal(result.failures.length, 2);
  assert.match(result.failures[0], /无法生成图片/);
});

test('断网环境运行真实中英文 OCR，切换面板保留进度、校对文字和语言设置', { timeout: 150000 }, async () => {
  await open('ocr_sample.png');
  await page.click('.rt-tab[data-tab="text"]');
  const result = await page.evaluate(async () => {
    const app = window.__app;
    const pending = app.editor.runOCR();
    app.openPanel('adjust');
    app.openPanel('ocr');
    const locked = document.querySelector('#pvLang').disabled;
    await pending;
    return { text: document.querySelector('#pvText').value, locked };
  });
  assert.equal(result.locked, true);
  assert.match(result.text.replace(/\s/g, ''), /文档识别测试/);
  assert.match(result.text, /TEST2026/);
  assert.match(result.text, /99\.6/);
  await page.fill('#pvText', '手工校对后的内容');
  await page.selectOption('#pvLang', 'eng');
  assert.equal(await page.inputValue('#ocrLang'), 'eng');
  await page.selectOption('#ocrLang', 'chi_sim');
  assert.equal(await page.inputValue('#pvLang'), 'chi_sim');
  await page.evaluate(() => {
    window.__app.closePanel();
    window.__app.openPanel('ocr');
  });
  assert.equal(await page.inputValue('#pvText'), '手工校对后的内容');
});

test('取消、异常和切换文件均释放 OCR 任务，迟到的识别结果不覆盖新内容', async () => {
  await open('ocr_sample.png');
  const result = await page.evaluate(async () => {
    const app = window.__app;
    const editor = app.editor;
    const original = Tesseract.createWorker;
    let released = 0;
    try {
      let finish;
      Tesseract.createWorker = () => new Promise(resolve => { finish = resolve; });
      const pending = editor.runOCR();
      editor.cancelOCR();
      await pending;
      const canceled = !editor.ocrBusy && editor.ocrStatus.includes('已取消');
      finish({ terminate() { released++; } });
      await Promise.resolve();
      Tesseract.createWorker = async () => { throw new Error('模拟初始化失败'); };
      await editor.runOCR();
      const recoverable = !editor.ocrBusy && editor.ocrStatus.includes('模拟初始化失败');
      Tesseract.createWorker = async () => ({
        recognize: async () => ({ data: { text: '重试成功' } }),
        terminate() { released++; }
      });
      await editor.runOCR();
      const retry = editor.ocrText;
      let resolveRecognition;
      editor.worker.recognize = () => new Promise(resolve => { resolveRecognition = resolve; });
      const last = editor.runOCR();
      await new Promise(resolve => setTimeout(resolve, 0));
      if (!resolveRecognition) throw new Error('未进入识别阶段');
      app.closeFile();
      resolveRecognition({ data: { text: '迟到的结果' } });
      await last;
      return { canceled, recoverable, retry, released, closed: !app.editor && editor.ocrText === retry };
    } finally { Tesseract.createWorker = original; }
  });
  assert.deepEqual(result, { canceled: true, recoverable: true, retry: '重试成功', released: 2, closed: true });
});
