/* DOM → .docx（WordprocessingML + JSZip 打包）
 * 支持：段落、标题 H1-H6、粗斜下划线删除线、字号字体颜色、高亮底色、上下标、
 *       对齐、行距段距、项目符号/编号、表格（跨行、跨列）、图片（data URI）、分页符、外部超链接。
 */

const TOTAL_WIDTH = 9026; // A4 正文宽度（twips）

const BLOCK_TAGS = new Set([
  'P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'UL', 'OL', 'LI',
  'TABLE', 'HR', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'FIGURE', 'HEADER', 'FOOTER'
]);

const escXml = (s) => String(s)
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  .replace(/"/g, '&quot;');

/* 把浏览器里常见的字体名映射成 Windows/Office 通用名 */
const FONT_MAP = [
  [/songti|simsun|^serif$/i, '宋体'],
  [/yahei|pingfang|sans-serif/i, '微软雅黑'],
  [/simhei|heiti|hei\b/i, '黑体'],
  [/kaiti|simkai/i, '楷体'],
  [/fangsong|simfang/i, '仿宋'],
  [/mono|consol|code/i, 'Consolas']
];
function normalizeFont(name) {
  const n = String(name || '').replace(/["']/g, '').trim();
  if (!n) return '宋体';
  for (const [re, to] of FONT_MAP) if (re.test(n)) return to;
  return n;
}

function rgbToHex(c) {
  if (!c) return null;
  if (c === 'transparent' || /rgba\(\s*0,\s*0,\s*0,\s*0\s*\)/.test(c)) return null;
  const m = c.match(/(\d+)[,\s]+(\d+)[,\s]+(\d+)/);
  if (!m) return null;
  return [1, 2, 3].map(i => (+m[i]).toString(16).padStart(2, '0')).join('').toUpperCase();
}

function px2hp(px) {
  const n = parseFloat(px);
  return isFinite(n) && n > 0 ? Math.max(2, Math.round(n * 1.5)) : 0;
}

function styleOf(el) {
  try { return getComputedStyle(el); } catch (e) { return null; }
}

function runProps(el) {
  const cs = styleOf(el);
  if (!cs) return '';
  const dec = (cs.textDecorationLine || cs.textDecoration || '');
  const p = {
    b: /bold|[6-9]00/.test(cs.fontWeight) || cs.fontWeight === 'bolder',
    i: /italic|oblique/.test(cs.fontStyle),
    u: /underline/.test(dec),
    strike: /line-through/.test(dec),
    color: rgbToHex(cs.color),
    size: px2hp(cs.fontSize),
    font: normalizeFont((cs.fontFamily || '').split(',')[0]),
    shd: rgbToHex(cs.backgroundColor),
    vert: cs.verticalAlign === 'super' ? 'superscript' : (cs.verticalAlign === 'sub' ? 'subscript' : null)
  };
  if (p.color === '17181A' || p.color === '000000') p.color = null;

  let x = '';
  const f = p.font || '宋体';
  x += `<w:rFonts w:ascii="${escXml(f)}" w:hAnsi="${escXml(f)}" w:eastAsia="${escXml(f)}"/>`;
  if (p.b) x += '<w:b/><w:bCs/>';
  if (p.i) x += '<w:i/><w:iCs/>';
  if (p.strike) x += '<w:strike/>';
  if (p.color) x += `<w:color w:val="${p.color}"/>`;
  if (p.size) x += `<w:sz w:val="${p.size}"/><w:szCs w:val="${p.size}"/>`;
  if (p.u) x += '<w:u w:val="single"/>';
  if (p.shd) x += `<w:shd w:val="clear" w:color="auto" w:fill="${p.shd}"/>`;
  if (p.vert) x += `<w:vertAlign w:val="${p.vert}"/>`;
  return x ? `<w:rPr>${x}</w:rPr>` : '';
}

function textRun(text, el) {
  if (!text) return '';
  return `<w:r>${runProps(el)}<w:t xml:space="preserve">${escXml(text)}</w:t></w:r>`;
}

function imageRun(img, ctx) {
  let src = img.currentSrc || img.src || '';
  if (!/^data:image\//i.test(src)) return textRun(img.alt || '［图片未嵌入］', img);
  // Word 不能直接打开部分浏览器图片格式。转换实际字节，避免只改扩展名导致图片损坏。
  if (!/^data:image\/(png|jpe?g|gif|bmp);base64,/i.test(src)) {
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth;
    canvas.height = img.naturalHeight;
    if (!canvas.width || !canvas.height || canvas.width * canvas.height > 40_000_000) {
      throw new Error('无法转换文档中的图片，请先将图片另存为 PNG 并重新插入');
    }
    canvas.getContext('2d').drawImage(img, 0, 0);
    src = canvas.toDataURL('image/png');
    canvas.width = 0;
  }
  const m = /^data:image\/(png|jpe?g|gif|bmp);base64,([\s\S]+)$/i.exec(src);
  if (!m) throw new Error('文档中的图片无法转换');
  const ext = m[1].toLowerCase().replace('jpeg', 'jpg');

  let u8;
  try {
    const bin = atob(m[2].replace(/\s/g, ''));
    u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
  } catch { throw new Error('文档中存在损坏的图片，请检查后重试'); }

  const idx = ctx.media.length + 1;
  const fileName = `image${idx}.${ext}`;
  ctx.media.push({ name: fileName, data: u8, ext });
  const rid = 'rId' + (100 + idx);

  const maxW = 5486400; // 6 inch
  let w = (img.naturalWidth || img.width || 320) * 9525;
  let h = (img.naturalHeight || img.height || 200) * 9525;
  if (w > maxW) { h = Math.round(h * maxW / w); w = maxW; }
  const id = idx;

  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">`
    + `<wp:extent cx="${w}" cy="${h}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `<wp:docPr id="${id}" name="Picture${id}"/>`
    + `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">`
    + `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:nvPicPr><pic:cNvPr id="${id}" name="${fileName}"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`
    + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
    + `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

function inlineNodes(nodes, ctx) {
  let out = '';
  for (const n of nodes) {
    if (n.nodeType === 3) {
      const t = n.nodeValue.replace(/\u00a0/g, ' ');
      if (!t) continue;
      out += textRun(t, n.parentElement || ctx.root);
    } else if (n.nodeType === 1) {
      const tag = n.tagName;
      if (n.style?.breakAfter === 'page' || n.style?.pageBreakAfter === 'always') {
        out += '<w:r><w:br w:type="page"/></w:r>';
        if (!n.childNodes.length) continue;
      }
      if (tag === 'A' && /^(https?:|mailto:)/i.test(n.getAttribute('href') || '')) {
        const id = 'link' + (ctx.links.push(n.href));
        out += `<w:hyperlink r:id="${id}">${inlineNodes(n.childNodes, ctx)}</w:hyperlink>`;
        continue;
      }
      if (tag === 'BR') { out += '<w:r><w:br/></w:r>'; continue; }
      if (tag === 'IMG') { out += imageRun(n, ctx); continue; }
      if (tag === 'SCRIPT' || tag === 'STYLE') continue;
      out += inlineNodes(Array.from(n.childNodes), ctx);
    }
  }
  return out;
}

function hasBlockChild(el) {
  return Array.from(el.children).some(c => BLOCK_TAGS.has(c.tagName));
}

function spacingXml(cs) {
  const mt = parseFloat(cs.marginTop) || 0;
  const mb = parseFloat(cs.marginBottom) || 0;
  const lh = parseFloat(cs.lineHeight) || 0;
  const size = parseFloat(cs.fontSize) || 0;
  let spacing = '';
  if (mt > 0) spacing += ` w:before="${Math.round(mt * 15)}"`;
  if (mb > 0) spacing += ` w:after="${Math.round(mb * 15)}"`;
  // 自动行距按 1/240 行计算。段前、段后和缩进以 1/20 磅为单位。
  if (lh > 0 && size > 0) spacing += ` w:line="${Math.round(lh / size * 240)}" w:lineRule="auto"`;
  const ml = parseFloat(cs.marginLeft) || 0;
  const ti = parseFloat(cs.textIndent) || 0;
  let indent = '';
  if (ml > 0) indent += ` w:left="${Math.round(ml * 15)}"`;
  if (ti > 0) indent += ` w:firstLine="${Math.round(ti * 15)}"`;
  if (ti < 0) indent += ` w:hanging="${Math.round(-ti * 15)}"`;
  return (spacing ? `<w:spacing${spacing}/>` : '') + (indent ? `<w:ind${indent}/>` : '');
}

function paraXml(el, ctx) {
  const cs = styleOf(el) || {};
  const tag = el.tagName;
  const hLevel = /^H([1-6])$/.test(tag) ? +tag[1] : 0;

  let pPr = '';
  if (hLevel) pPr += `<w:pStyle w:val="Heading${hLevel}"/>`;
  pPr += spacingXml(cs);

  const al = cs.textAlign || '';
  if (al === 'center') pPr += '<w:jc w:val="center"/>';
  else if (al === 'right') pPr += '<w:jc w:val="right"/>';
  else if (al === 'justify') pPr += '<w:jc w:val="both"/>';

  const runs = inlineNodes(Array.from(el.childNodes), ctx);
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
}

function listXml(list, ctx) {
  const numId = list.tagName === 'OL' ? 2 : 1;
  let out = '';
  Array.from(list.children).forEach(li => {
    if (li.tagName !== 'LI') return;
    const nested = Array.from(li.children).filter(c => c.tagName === 'UL' || c.tagName === 'OL');
    const contents = Array.from(li.childNodes).filter(node => !nested.includes(node));
    let pPr = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr>`;
    out += `<w:p><w:pPr>${pPr}</w:pPr>${inlineNodes(contents, ctx)}</w:p>`;
    nested.forEach(sub => {
      const subNum = sub.tagName === 'OL' ? 2 : 1;
      Array.from(sub.children).forEach(sli => {
        if (sli.tagName !== 'LI') return;
        out += `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="${subNum}"/></w:numPr></w:pPr>`
          + `${inlineNodes(Array.from(sli.childNodes), ctx)}</w:p>`;
      });
    });
  });
  return out;
}

// HTML 省略被上行合并的格子。Word 每一行都需要写出 vMerge 的延续单元格。
function tableGrid(rows) {
  const active = new Map();
  return rows.map((row, rowIndex) => {
    const cells = [];
    let column = 0;
    const continueSpans = () => {
      while (active.has(column)) {
        const cell = active.get(column);
        cells.push({ ...cell, merge: 'continue' });
        if (cell.lastRow === rowIndex) active.delete(column);
        column += cell.span;
      }
    };
    for (const td of row.cells) {
      continueSpans();
      const span = td.colSpan || 1;
      const lastRow = Math.min(rows.length - 1, rowIndex + (td.rowSpan || rows.length) - 1);
      const cell = { td, span, lastRow };
      if (lastRow > rowIndex) {
        cell.merge = 'restart';
        active.set(column, cell);
      }
      cells.push(cell);
      column += span;
    }
    continueSpans();
    return { cells, width: column };
  });
}

function tableXml(tbl, ctx) {
  const rows = Array.from(tbl.rows || []);
  if (!rows.length) return '';
  const gridRows = tableGrid(rows);
  const colCount = gridRows.reduce((max, row) => Math.max(max, row.width), 1);
  const colW = Math.floor(TOTAL_WIDTH / colCount);

  const b = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`;
  const tblPr = `<w:tblPr><w:tblW w:w="${TOTAL_WIDTH}" w:type="dxa"/>`
    + `<w:tblBorders>${b('top')}${b('left')}${b('bottom')}${b('right')}${b('insideH')}${b('insideV')}</w:tblBorders>`
    + `<w:tblLayout w:type="fixed"/></w:tblPr>`;

  let grid = '';
  for (let i = 0; i < colCount; i++) grid += `<w:gridCol w:w="${colW}"/>`;

  let body = '';
  gridRows.forEach(row => {
    body += '<w:tr>';
    row.cells.forEach(({ td, span, merge }) => {
      const cs = styleOf(td) || {};
      const fill = rgbToHex(cs.backgroundColor);
      let tcPr = `<w:tcW w:w="${colW * span}" w:type="dxa"/>`;
      if (span > 1) tcPr += `<w:gridSpan w:val="${span}"/>`;
      if (merge) tcPr += `<w:vMerge w:val="${merge}"/>`;
      if (fill && fill !== 'F4F5F7' && fill !== 'FFFFFF') tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
      const inner = merge === 'continue' ? '<w:p/>' : blocksXml(td, ctx);
      body += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner || '<w:p/>'}</w:tc>`;
    });
    body += '</w:tr>';
  });

  return `<w:tbl>${tblPr}<w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`;
}

function blocksXml(container, ctx) {
  let out = '';
  let buf = [];

  const flush = () => {
    if (!buf.length) return;
    const runs = inlineNodes(buf, ctx);
    if (runs) out += `<w:p>${runs}</w:p>`;
    buf = [];
  };

  Array.from(container.childNodes).forEach(n => {
    if (n.nodeType === 3) {
      if (n.nodeValue && n.nodeValue.trim()) buf.push(n);
      return;
    }
    if (n.nodeType !== 1) return;
    const tag = n.tagName;
    if (tag === 'SCRIPT' || tag === 'STYLE') return;
    if (tag === 'BR') { buf.push(n); return; }
    if (n.style?.breakAfter === 'page' || n.style?.pageBreakAfter === 'always') {
      flush();
      out += `<w:p>${inlineNodes([n], ctx)}</w:p>`;
      return;
    }

    if (tag === 'IMG') {
      flush();
      out += `<w:p>${imageRun(n, ctx)}</w:p>`;
      return;
    }
    if (tag === 'HR') {
      flush();
      out += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="999999"/></w:pBdr></w:pPr></w:p>';
      return;
    }
    if (tag === 'TABLE') { flush(); out += tableXml(n, ctx); return; }
    if (tag === 'UL' || tag === 'OL') { flush(); out += listXml(n, ctx); return; }
    if (tag === 'P' || tag === 'DIV' || /^H[1-6]$/.test(tag) || tag === 'BLOCKQUOTE' || tag === 'PRE') {
      flush();
      if (hasBlockChild(n) && tag !== 'P') out += blocksXml(n, ctx);
      else out += paraXml(n, ctx);
      return;
    }
    buf.push(n);
  });
  flush();
  return out;
}

/* ---------------- 静态部件 ---------------- */

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Default Extension="jpg" ContentType="image/jpeg"/>
<Default Extension="gif" ContentType="image/gif"/>
<Default Extension="bmp" ContentType="image/bmp"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;

const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr>
<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>
<w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>
<w:rPr><w:b/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr>
<w:rPr><w:b/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr>
<w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="heading 5"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:outlineLvl w:val="4"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading6"><w:name w:val="heading 6"/><w:basedOn w:val="Normal"/><w:qFormat/>
<w:pPr><w:keepNext/><w:outlineLvl w:val="5"/></w:pPr><w:rPr><w:b/><w:sz w:val="21"/></w:rPr></w:style>
</w:styles>`;

const NUMBERING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="300"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr></w:lvl>
<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="840" w:hanging="300"/></w:pPr></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="2"><w:multiLevelType w:val="hybridMultilevel"/>
<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="420" w:hanging="300"/></w:pPr></w:lvl>
<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="840" w:hanging="300"/></w:pPr></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
</w:numbering>`;

function coreProps(title, author) {
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"
 xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>${escXml(title)}</dc:title><dc:creator>${escXml(author)}</dc:creator>
<cp:lastModifiedBy>${escXml(author)}</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>
</cp:coreProperties>`;
}

const APP_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>Office Viewer for Edge</Application><DocSecurity>0</DocSecurity>
</Properties>`;

/* ---------------- 主入口 ---------------- */
export async function buildDocx(rootEl, { title = '未命名文档', author = 'Office 预览器' } = {}) {
  const ctx = { media: [], links: [], root: rootEl };
  const loading = Array.from(rootEl.querySelectorAll('img')).filter(img => !img.complete && img.src.startsWith('data:'));
  if (loading.length) await Promise.all(loading.map(img => img.decode()));
  let body = blocksXml(rootEl, ctx);
  if (!body) body = '<w:p/>';

  const docBody = body + (body.endsWith('</w:tbl>') ? '<w:p/>' : '')
    + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
    + '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/>'
    + '<w:cols w:space="425"/><w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr>';

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
<w:body>${docBody}</w:body></w:document>`;

  let rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`;
  ctx.media.forEach((m, i) => {
    rels += `<Relationship Id="rId${101 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.name}"/>`;
  });
  ctx.links.forEach((href, i) => {
    rels += `<Relationship Id="link${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escXml(href)}" TargetMode="External"/>`;
  });
  rels += '</Relationships>';

  const zip = new JSZip();
  zip.file('[Content_Types].xml', CONTENT_TYPES);
  zip.folder('_rels').file('.rels', ROOT_RELS);
  zip.folder('docProps').file('core.xml', coreProps(title, author));
  zip.folder('docProps').file('app.xml', APP_XML);
  const word = zip.folder('word');
  word.file('document.xml', documentXml);
  word.file('styles.xml', STYLES);
  word.file('numbering.xml', NUMBERING);
  word.folder('_rels').file('document.xml.rels', rels);
  ctx.media.forEach((m) => word.folder('media').file(m.name, m.data));

  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE', compressionOptions: { level: 6 } });
}

/* 纯文本导出 */
export function docToText(rootEl) {
  const out = [];
  const walk = (node) => {
    Array.from(node.childNodes).forEach(n => {
      if (n.nodeType === 3) { out.push(n.nodeValue); return; }
      if (n.nodeType !== 1) return;
      const tag = n.tagName;
      if (tag === 'BR') { out.push('\n'); return; }
      if (tag === 'TD' || tag === 'TH') { walk(n); out.push('\t'); return; }
      if (tag === 'TR') { walk(n); out.push('\n'); return; }
      if (BLOCK_TAGS.has(tag)) { walk(n); out.push('\n'); return; }
      walk(n);
    });
  };
  walk(rootEl);
  return out.join('').replace(/\n{3,}/g, '\n\n').replace(/[ \t]+\n/g, '\n').trim();
}
