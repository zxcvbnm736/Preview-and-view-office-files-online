/* 统一处理 OA 链接、下载回执和本地文件命名。错误信息不包含原始链接。 */
import { baseName, detectKind, extOf } from './common.js';

function decoded(value) {
  try { return decodeURIComponent(value); } catch { return value; }
}

function leaf(value) {
  return (value || '').split(/[\\/]/).pop().replace(/[\u0000-\u001f]/g, '').trim();
}

export function attachmentName(disposition = '') {
  // 部分附件接口同时返回 ASCII 名和带语言标记的 UTF-8 名。
  const star = /(?:^|;)\s*filename\*\s*=\s*"?utf-8'[^']*'([^;"\r\n]+)/i.exec(disposition);
  const plain = /(?:^|;)\s*filename\s*=\s*(?:"([^"]+)"|([^;\r\n]+))/i.exec(disposition);
  return leaf(decoded(star?.[1] || plain?.[1] || plain?.[2] || ''));
}

export function extensionForMime(type) {
  const mime = (type || '').split(';')[0].trim().toLowerCase();
  if (mime.includes('wordprocessingml')) return 'docx';
  if (mime.includes('spreadsheetml')) return 'xlsx';
  if (mime.includes('word.document.macroenabled')) return 'docm';
  if (mime.includes('excel.sheet.macroenabled')) return 'xlsm';
  return ({
    'application/msword': 'doc', 'application/vnd.ms-excel': 'xls',
    'text/csv': 'csv', 'application/csv': 'csv', 'text/tab-separated-values': 'tsv',
    'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/bmp': 'bmp',
    'image/gif': 'gif', 'image/avif': 'avif', 'image/x-icon': 'ico'
  })[mime] || '';
}

export function allowedSource(value) {
  try {
    const url = new URL(value);
    return ['http:', 'https:', 'file:'].includes(url.protocol) || /^data:image\//i.test(value);
  } catch { return false; }
}

export async function fetchAttachment(url, hint, signal) {
  if (!allowedSource(url)) throw new Error('此类链接无法直接读取，请将文件下载后拖入窗口。');
  let res;
  try {
    res = await fetch(url, { credentials: 'include', signal });
  } catch (error) {
    if (signal.aborted) throw error;
    throw new Error('链接无法访问。请确认网络、登录状态和站点访问权限。');
  }
  if (!res.ok) throw new Error('服务器返回 HTTP ' + res.status + '，请确认链接和登录状态。');
  const disposition = attachmentName(res.headers.get('Content-Disposition') || '');
  const mime = res.headers.get('Content-Type') || '';
  const path = new URL(res.url || url);
  const fromURL = path.protocol === 'data:' ? '' : leaf(decoded(path.pathname.split('/').pop()));
  const names = path.protocol === 'data:' ? ['图片'] : [disposition, leaf(hint), fromURL].filter(Boolean);
  const name = names.find(n => detectKind(n)) || names[0] || '附件';
  if (/\b(?:text\/html|application\/xhtml\+xml)\b/i.test(mime)) {
    await res.body?.cancel();
    throw new Error('服务器返回了网页，请回到原平台重新登录或下载原文件。');
  }
  const blob = await res.blob();
  return new File([blob], name, { type: blob.type || mime });
}

// CSV 第一列可能恰好以 PK 开头，不能只检查前两个字符。
function hasZipHeader(bytes) {
  return bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4;
}

async function sniff(bytes, file) {
  if (hasZipHeader(bytes)) {
    let zip;
    try { zip = await JSZip.loadAsync(file); }
    catch { throw new Error('压缩文件不完整，请重新获取原文件。'); }
    if (zip.file('word/document.xml')) return 'docx';
    if (zip.file('xl/workbook.xml')) return 'xlsx';
    throw new Error('未找到可读取的 Word 文档或 Excel 工作簿。');
  }
  if (bytes[0] === 0xff && bytes[1] === 0xd8) return 'jpg';
  if (bytes[0] === 0x89 && bytes[1] === 0x50) return 'png';
  const ascii = String.fromCharCode(...bytes.subarray(0, 12));
  if (/^GIF8/.test(ascii)) return 'gif';
  if (/^RIFF....WEBP/s.test(ascii)) return 'webp';
  if (/^BM/.test(ascii)) return 'bmp';
  if (/^....ftypavif/s.test(ascii)) return 'avif';
  return '';
}

export async function describeFile(file, givenName = file.name) {
  if (!file.size) throw new Error('文件为空，无法预览。');
  let name = leaf(givenName) || '未命名';
  const ext = extOf(name);
  const head = new Uint8Array(await file.slice(0, 1024).arrayBuffer());
  const text = new TextDecoder().decode(head).trimStart();
  if (/^(?:<!--[\s\S]*?-->\s*)*<(?:!doctype\s+html|html\b|head\b|body\b|form\b)/i.test(text)) {
    throw new Error('内容是网页，可能为登录页或错误提示。请检查原文件。');
  }
  const ole = head[0] === 0xd0 && head[1] === 0xcf && head[2] === 0x11 && head[3] === 0xe0;
  const zip = hasZipHeader(head);
  const known = detectKind(name);
  const mimeExt = extensionForMime(file.type);
  // 只在接口缺少可靠的格式信息时检查压缩目录，避免正常文件被重复解包。
  let inferred = '';
  if (!known || (zip && !['docx', 'docm', 'xlsx', 'xlsm'].includes(ext))) {
    inferred = await sniff(head, file) || mimeExt;
  }
  if (inferred) {
    const stem = /\.(?:php|ashx|aspx|do|jsp|bin|dat|tmp)$/i.test(name) ? baseName(name) : name;
    name = stem + '.' + inferred;
  }
  if (extOf(name) === 'doc') throw new Error('旧版 .doc 请先用 Word 或 WPS 另存为 .docx。');
  if (['docx', 'docm', 'xlsx', 'xlsm'].includes(extOf(name)) && !zip) {
    throw new Error(ole ? '文件可能已加密或使用旧格式，请先另存为无密码的新版文件。' : '文件内容与扩展名不符，请确认原文件完整。');
  }
  const kind = detectKind(name, file.type);
  if (!kind) throw new Error('暂不支持该文件类型，请选择 Word、Excel 或常见图片。');
  // 接口偶尔把 XLSX 的 MIME 标为 CSV，应优先使用已确认的压缩包类型。
  if (zip && kind === 'sheet' && /csv|tab-separated-values/i.test(file.type)) {
    file = new File([file], name, { lastModified: file.lastModified });
  }
  return { file, name, kind };
}

export async function reportPreview(downloadId, ok) {
  if (downloadId == null || !/^\d+$/.test(downloadId)) return;
  try {
    return await chrome.runtime.sendMessage({ type: 'preview-result', downloadId: Number(downloadId), ok });
  } catch {
    // 后台可能已重启，此时保留原下载，也不重新发起请求。
  }
}
