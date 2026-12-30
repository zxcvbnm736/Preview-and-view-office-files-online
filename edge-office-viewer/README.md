# Edge Office Viewer

在 Microsoft Edge 里预览和轻量编辑 Word、Excel 与图片。扩展内置简体中文和英文 OCR，可离线提取图片文字。修改后通过浏览器下载副本，保留原件。

![使用测试图片在 Edge 中离线识别中英文](docs/preview.png)

## 快速开始

1. 下载并解压仓库，或克隆到本地固定目录。
2. 在 Edge 地址栏打开 `edge://extensions/`，开启开发人员模式，点击“加载解压缩的扩展”。
3. 选择 [extension](extension) 文件夹。该层直接包含 [manifest.json](extension/manifest.json)，加载时无需安装 Node.js 或执行构建。
4. 点击扩展图标，拖入文件或选择“新建文档”“新建表格”。可以先用 [测试文件](tests/fixtures) 体验。

若已有其他版本，请先保存编辑内容并停用旧版，避免重复处理同一次下载。

## 功能

| 类型 | 常用操作 | 导出 |
| --- | --- | --- |
| Word | 打开 DOCX，查看大纲，编辑正文、图片和表格 | DOCX、TXT、HTML、打印为 PDF |
| Excel | 打开 XLSX、XLS、CSV 和 TSV，核对多张工作表，排序，使用常见公式 | XLSX、当前工作表的 CSV 或 HTML、打印当前分段 |
| 图片 | 缩放、旋转、翻转、调整亮度和对比度 | PNG、JPEG、打印为 PDF |
| 文字识别 | 识别简体中文和英文，校对、复制、取消识别和重试 | TXT |

**打开网页附件**　右键点击链接或图片，选择 Office 预览器。默认开启“下载即预览”，在右上角可关闭。扩展仅在成功预览后尝试取消仍在进行的对应下载，已完成的下载会保留。遇到登录页、一次性链接或临时链接时，可将下载好的文件拖入预览器。

**保存与切换**　Ctrl+O 打开文件，Ctrl+S 下载副本，Ctrl+Shift+S 选择导出格式。Word 支持 Ctrl+Z 撤销和 Ctrl+Y 重做。OCR 校对结果要单独导出 TXT。关闭前请核对浏览器下载列表，扩展不会自动备份草稿。

## 数据与权限

文件解析、编辑及 OCR 在本机运行，无需配置云端接口。打开在线附件时，浏览器会请求来源站点，可能携带该站点的登录信息。下载即预览可能对同一链接发起第二次请求。

| 清单权限 | 用途 |
| --- | --- |
| `contextMenus` | 为链接和图片提供右键入口 |
| `downloads` | 观察下载状态、处理附件预览、确认副本保存结果 |
| `storage` | 在本机保存和同步预览开关 |
| `<all_urls>` | 读取不同站点的在线附件，属于较宽的站点访问权限 |

## 使用边界

- 旧版 DOC 请先转换为 DOCX。DOCM 和 XLSM 按普通文档和工作簿处理，宏不会执行或保留。复杂版式、图表、修订、外部引用和部分公式可能无法完整还原，重要文件请保留原件。
- 工作簿按每表 5,000 行、256 列及全工作簿 50 万个有效或带样式的单元格限制导入。长表分段显示。打印或导出 PDF 只包含当前分段，CSV 和 HTML 覆盖当前工作表全部行的显示值。
- 图片编辑上限为 4,000 万像素，单边不超过 32,767 像素。动图按静态画面处理。OCR 任务超时为 120 秒，识别结果需人工核对。

## 开发与测试

扩展采用 Manifest V3 和原生 JavaScript 模块。修改 [extension](extension) 中的代码后，在扩展管理页重新加载并重新打开预览页。

| 位置 | 职责 |
| --- | --- |
| [background.js](extension/background.js) | 右键菜单、附件任务和预览回执 |
| [app.js](extension/viewer/app.js)、[attachments.js](extension/viewer/attachments.js)、[download.js](extension/viewer/download.js) | 界面、文件识别与打开、下载结果确认 |
| [word.js](extension/viewer/word.js)、[docx-writer.js](extension/viewer/docx-writer.js) | 文档编辑和 DOCX 导出 |
| [sheet.js](extension/viewer/sheet.js)、[sheet-data.js](extension/viewer/sheet-data.js)、[sheet-formula.js](extension/viewer/sheet-formula.js) | 工作表交互、读写和公式计算 |
| [image.js](extension/viewer/image.js) | 图片变换、OCR 任务和识别结果 |
| [tests](tests) | 自动化回归脚本和虚构示例文件 |

开发测试需要 Node.js 22 或更高版本和 Microsoft Edge。以下命令在仓库根目录执行。

```powershell
npm ci
npm test
```

Windows 下会检测 Edge 的常用安装位置。安装路径不同时可将环境变量 `EDGE_PATH` 设为浏览器可执行文件的完整路径。未找到 Edge 时可运行 `npx playwright install chromium` 安装备用 Chromium。浏览器测试使用临时配置，附件服务只监听本机随机端口。测试不需要真实账号。

在 Windows 上运行 `npm run pack:edge`，或在 PowerShell 中执行 [package.ps1](package.ps1)。脚本读取清单版本，检查扩展文件并输出 `dist/office-viewer-1.2.0.zip`。扩展包内含运行依赖和第三方许可，不含测试、截图和开发依赖。

## 第三方组件

各组件的版本、来源及许可原文见 [第三方声明](THIRD_PARTY_NOTICES.md)。
