import test from 'node:test';
import assert from 'node:assert/strict';
import { SheetEditor } from '../extension/viewer/sheet.js';
import { readWorkbook, parseDelimited, quoteField, parseValue } from '../extension/viewer/sheet-data.js';
import { shiftReferences } from '../extension/viewer/sheet-formula.js';
import { launchViewer, fixture } from './browser.mjs';

test('表格公式处理负数舍入、错误引用、文本通配符、空值和循环引用', () => {
  const ed = new SheetEditor({});
  ed.sheet.cells = [
    [null, { f: '1/0' }, { v: '文字' }, { v: 4 }, { f: 'E1' }],
    [null, null, { v: '文本' }]
  ];
  const checks = [
    ['ROUND(-1.5,0)', '-2'], ['ROUNDUP(-1.1,0)', '-2'], ['ROUNDDOWN(-1.9,0)', '-1'],
    ['IFERROR(B1,3)', '3'], ['ISERROR(B1)', 'TRUE'], ['COUNTIF(C1:C2,"*")', '2'],
    ['AVERAGEIF(C1:C2,"*",D1:D2)', '4'], ['COUNTIF(C1:C2,">0.1")', '0'],
    ['SUM(.25,.5)', '0.75'], ['"A""B"&1+2', 'A"B3'], ['E1', '#循环引用!'],
    ['COUNTBLANK(C1:C8)', '6'], ['COUNTIF(C1:C8,"")', '6'], ['ISERROR("#标签")', 'FALSE'],
    ['AVERAGE(G1:G2)', '#DIV/0!'], ['MOD(-3,2)', '1'], ['SUM(1,2', '#VALUE!']
  ];
  for (const [f, expected] of checks) {
    ed.setCellValue(0, 0, '=' + f, true);
    assert.equal(ed.displayOf(0, 0), expected, f);
  }
});

test('插行、删列、排序后更新 A1 引用，跳过其他表、常量与绝对行', () => {
  const operation = { owner: '表1', target: '表1', axis: 'r', at: 1, n: 2, insert: true };
  assert.equal(shiftReferences('SUM(A1:A8)+$B$3+"A3"+表2!C2', operation), 'SUM(A1:A10)+$B$5+"A3"+表2!C2');
  assert.equal(shiftReferences("'表1'!A2+SUM(A1:A4)", { ...operation, insert: false }), '#REF!+SUM(A1:A2)');
  assert.equal(shiftReferences('A2+B2+$C$4+SUM(A:D)', { ...operation, axis: 'c', insert: false }), 'A2+#REF!+#REF!+SUM(A:B)');
  assert.equal(shiftReferences('A1+$B$3+LOG10(100)', { rowOffset: 2 }), 'A3+$B$3+LOG10(100)');
});

test('CSV / TSV 兼容中文编码、长编号、引号、字段内换行和剪贴板尾部换行', async () => {
  const text = '编号,名称,备注\r\n00123,水泵,"一行\r\n二行""说明"""\r\n1234567890123456789,数量,2';
  const result = await readWorkbook(new TextEncoder().encode(text), '采购.csv');
  const rows = result.sheets[0].cells;
  assert.equal(rows[1][0].v, '00123');
  assert.equal(rows[1][1].v, '水泵');
  assert.equal(rows[1][2].v, '一行\r\n二行"说明"');
  assert.equal(rows[2][0].v, '1234567890123456789');
  assert.equal(rows[2][2].v, 2);
  const gbk = await readWorkbook(Uint8Array.from([0xd6, 0xd0, 9, 0xce, 0xc4]), '中文.tsv');
  assert.deepEqual(gbk.sheets[0].cells[0].map(c => c.v), ['中', '文']);
  const tsv = ['a\tb', '组\n件', '"1"'].map(v => quoteField(v, '\t')).join('\t') + '\r\n';
  assert.deepEqual(parseDelimited(tsv, '\t'), [['a\tb', '组\n件', '"1"']]);
  assert.equal(parseValue('1,2'), '1,2');
  assert.throws(() => parseDelimited('x\ny', '\t', 4999), /5000/);
  await assert.rejects(readWorkbook(new Uint8Array(1), '工作表.xlsx'), /Excel/);
});

test('Edge 表格实测，跨表公式、带样式导出及回读、排序、编辑、边界与分段显示', async () => {
  const { page, errors, close } = await launchViewer();
  try {
    const open = async name => {
      await page.setInputFiles('#filePicker', fixture(name));
      await page.waitForFunction(n => window.__app.editor?.name === n, name, { timeout: 10000 });
    };
    await open('formula-test.xlsx');
    const result = await page.evaluate(() => {
      const ed = window.__app.editor;
      return [[1, 1], [3, 1], [1, 7], [2, 7], [6, 7]].map(([r, c]) => ed.displayOf(r, c));
    });
    assert.deepEqual(result, ['示例商品甲', '未找到', '2', '0.26', '带空格的表名 OK']);

    await open('styled-test.xlsx');
    const roundTrip = await page.evaluate(async () => {
      const { writeWorkbook, readWorkbook } = await import('./sheet-data.js');
      const ed = window.__app.editor;
      ed.setCellValue(2, 1, '新的文具');
      ed.sheet.cells[6] = [{ v: 45123.5, s: { formatCode: 'yyyy-mm-dd hh:mm' } }];
      ed.sheets.push({ name: "R&D's", cells: [[{ v: 8 }, { f: 'A1*3' }, { f: 'A1>2' }, { f: '1/0' }]], merges: [], cols: {} });
      const buf = await writeWorkbook(ed.sheets, false, (r, c, name) => ed.valueOf(r, c, null, name));
      const book = await readWorkbook(buf, '副本.xlsx');
      const [first, second] = book.sheets;
      return {
        title: first.cells[0][0].s.bg, text: first.cells[2][1].v, sum: first.cells[5][5].v,
        percent: first.cells[2][4].s.formatCode, date: first.cells[6][0].v, fmt: first.cells[6][0].s.formatCode,
        merge: first.merges[0], initialWidth: ed.sheet.cols[1], width: first.cols[1], formula: second.cells[0][1], boolean: second.cells[0][2].v, error: second.cells[0][3].error
      };
    });
    assert.equal(roundTrip.title, '#2F6BFF');
    assert.equal(roundTrip.text, '新的文具');
    assert.equal(roundTrip.sum, 787);
    assert.equal(roundTrip.percent, '0.00%');
    assert.equal(roundTrip.date, 45123.5);
    assert.equal(roundTrip.fmt, 'yyyy-mm-dd hh:mm');
    assert.equal(roundTrip.merge.cs, 6);
    assert.ok(roundTrip.initialWidth > 88);
    assert.equal(roundTrip.width, roundTrip.initialWidth);
    assert.equal(roundTrip.formula.v, 24);
    assert.equal(roundTrip.formula.f, 'A1*3');
    assert.equal(roundTrip.boolean, true);
    assert.equal(roundTrip.error, '#DIV/0!');

    page.on('dialog', d => d.accept());
    await page.evaluate(() => window.__app.newBlank('sheet'));
    await page.locator('#fxInput').fill('00123');
    await page.locator('[data-r="1"][data-c="0"]').click();
    assert.equal(await page.locator('[data-r="0"][data-c="0"]').textContent(), '00123');
    await page.locator('[data-r="0"][data-c="0"]').dblclick();
    await page.locator('.cell-edit').fill('');
    await page.locator('.cell-edit').press('Enter');
    assert.equal(await page.locator('[data-r="0"][data-c="0"]').textContent(), '');

    const sorted = await page.evaluate(() => {
      const ed = window.__app.editor;
      ed.sel = { r: 0, c: 0, r2: 2, c2: 2 };
      ed.pasteTsv('3\t三\t=A1*2\n1\t一\t=A2*2\n2\t二\t=A3*2\n');
      ed.sortSel(true);
      return ed.sheet.cells.map((row, r) => [row[0].v, row[1].v, ed.valueOf(r, 2)]);
    });
    assert.deepEqual(sorted, [[1, '一', 2], [2, '二', 4], [3, '三', 6]]);
    const bound = await page.evaluate(async () => {
      const ed = window.__app.editor;
      const { readWorkbook } = await import('./sheet-data.js');
      const build = count => {
        const book = XLSX.utils.book_new();
        const sheet = { '!ref': 'A1:A' + count, ['A' + count]: { t: 's', v: '末行数据' } };
        XLSX.utils.book_append_sheet(book, sheet, '清单');
        return XLSX.write(book, { bookType: 'xlsx', type: 'array' });
      };
      let rejected = false;
      try { await readWorkbook(build(5001), '超限.xlsx'); }
      catch (error) { rejected = error.message.includes('5000'); }
      const book = await readWorkbook(build(4500), '长表.xlsx');
      ed.sheets = book.sheets;
      ed.switchSheet(0);
      return [rejected, ed.displayOf(4499, 0), ed.cellEls.size];
    });
    assert.deepEqual(bound, [true, '末行数据', 13000]);
    await page.locator('.sheet-pager button').last().click();
    assert.equal(await page.locator('#nameBox').textContent(), 'A501');
    const preview = await page.evaluate(() => {
      const ed = window.__app.editor;
      const csv = ed.exportText('csv', '表格');
      const html = ed.exportText('html', '表格');
      window.dispatchEvent(new Event('beforeprint'));
      const note = ed.table.caption?.textContent;
      window.dispatchEvent(new Event('afterprint'));
      return [csv.endsWith('末行数据'), html.includes('<td>末行数据</td>'), note, ed.table.caption];
    });
    assert.deepEqual(preview, [true, true, '清单 · 仅打印当前页第 501–1000 行，工作表数据截至第 4500 行', null]);
    assert.deepEqual(errors, []);
  } finally { await close(); }
});
