/* 下载 ID 只说明请求已经开始。等浏览器确认落盘，调用方才能清除未保存标记。 */
const cancelled = () => new DOMException('已取消保存', 'AbortError');

export function waitForDownload(api, id, timeout = 120000) {
  return new Promise((resolve, reject) => {
    const finish = error => {
      clearTimeout(timer);
      api.onChanged.removeListener(changed);
      api.onErased?.removeListener(erased);
      if (error) reject(error);
      else resolve(true);
    };
    const check = (state, reason) => {
      if (state === 'complete') finish();
      if (state === 'interrupted') {
        finish(reason === 'USER_CANCELED' ? cancelled() : new Error('下载中断，请在浏览器下载列表中检查。'));
      }
    };
    const changed = delta => {
      if (delta.id === id) check(delta.state?.current, delta.error?.current);
    };
    const erased = other => {
      if (other === id) finish(new Error('下载记录已被移除，无法确认是否保存。'));
    };
    const timer = setTimeout(() => finish(new Error('暂未确认下载完成，请检查浏览器下载列表。')), timeout);
    api.onChanged.addListener(changed);
    api.onErased?.addListener(erased);
    // 小文件可能在注册监听之前就已经写完，补查一次当前状态。
    api.search({ id }).then(([item]) => {
      if (item) check(item.state, item.error);
    }).catch(() => { /* 状态事件仍可确认结果 */ });
  });
}

function clickDownload(url, filename) {
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  try { link.click(); } finally { link.remove(); }
}

// 普通保存用 download 属性指定原文件名。根据此副本独有的 Blob URL 关联真实下载，
// 避免部分环境把 Blob 的随机编号当作文件名，或把同时下载的其他文件误判为本次保存。
function startNamedDownload(api, url, filename) {
  return new Promise((resolve, reject) => {
    const cleanup = () => {
      clearTimeout(timer);
      api.onCreated.removeListener(created);
    };
    const created = item => {
      if (item.url !== url && item.finalUrl !== url) return;
      cleanup();
      resolve(item.id);
    };
    const timer = setTimeout(() => {
      cleanup();
      reject(new Error('未收到下载确认，请检查浏览器下载列表。'));
    }, 30000);
    api.onCreated.addListener(created);
    try { clickDownload(url, filename); }
    catch (error) { cleanup(); reject(error); }
  });
}

export async function downloadBlob(blob, filename, { saveAs = false } = {}) {
  if (!blob) throw new Error('导出内容生成失败。');
  const url = URL.createObjectURL(blob);
  const api = globalThis.chrome?.downloads;
  if (!api?.download) {
    // 独立网页演示模式没有扩展 API，无法验证写入结果。
    clickDownload(url, filename);
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    return false;
  }
  try {
    if (!saveAs && api.onCreated) {
      const id = await startNamedDownload(api, url, filename);
      return await waitForDownload(api, id);
    }
    let id;
    try {
      id = await api.download({ url, filename, saveAs, conflictAction: 'uniquify' });
    } catch {
      // 取消对话框和下载启动失败都可能在此处拒绝。切勿再次触发下载。
      throw new Error('保存已取消或无法启动下载，当前修改仍保留。');
    }
    if (!Number.isInteger(id)) throw cancelled();
    return await waitForDownload(api, id);
  } finally {
    URL.revokeObjectURL(url);
  }
}
