// 在临时浏览器配置中加载扩展，永远不接触用户的日常配置和下载目录。
import { createRequire } from 'node:module';
import { existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const { chromium } = createRequire(import.meta.url)('playwright');
const extension = process.env.EXTENSION_DIR || fileURLToPath(new URL('../extension', import.meta.url));
export const fixture = name => path.join(fileURLToPath(new URL('./fixtures/', import.meta.url)), name);

export async function launchViewer() {
  const executablePath = process.env.EDGE_PATH || [
    process.env['ProgramFiles(x86)'], process.env.ProgramFiles, process.env.LOCALAPPDATA
  ].filter(Boolean).map(root => path.join(root, 'Microsoft/Edge/Application/msedge.exe')).find(existsSync);
  const dir = path.resolve(extension);
  const context = await chromium.launchPersistentContext('', {
    executablePath, headless: true, acceptDownloads: true, viewport: { width: 1366, height: 850 },
    args: ['--no-first-run', '--disable-extensions-except=' + dir, '--load-extension=' + dir]
  });
  try {
    const worker = context.serviceWorkers().find(w => w.url().endsWith('/background.js'))
      || await context.waitForEvent('serviceworker', { predicate: w => w.url().endsWith('/background.js'), timeout: 15000 });
    const url = new URL('./viewer/viewer.html', worker.url()).href;
    const page = await context.newPage();
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.goto(url);
    await page.waitForFunction(() => !!window.__app, null, { timeout: 10000 });
    return { context, page, worker, url, errors, close: () => context.close() };
  } catch (error) {
    await context.close();
    throw error;
  }
}
