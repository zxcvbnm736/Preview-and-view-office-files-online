# 第三方组件

扩展在本地加载下列组件。表中的版本根据随附文件与上游发布文件的逐字节比对确定。许可文本与对应组件一同打包。

| 组件 | 来源 | 扩展内文件 | 许可文本 |
| --- | --- | --- | --- |
| Mammoth.js | [mammoth 1.8.0](https://www.npmjs.com/package/mammoth/v/1.8.0) | `libs/mammoth.browser.min.js` | [BSD-2-Clause](extension/licenses/mammoth.txt) |
| SheetJS CE | [xlsx 0.18.5](https://www.npmjs.com/package/xlsx/v/0.18.5) | `libs/xlsx.full.min.js` | [Apache-2.0](extension/licenses/sheetjs.txt) |
| JSZip | [jszip 3.10.1](https://www.npmjs.com/package/jszip/v/3.10.1) | `libs/jszip.min.js` | [MIT 或 GPLv3](extension/licenses/jszip.txt) |
| Tesseract.js | [tesseract.js 5.1.1](https://www.npmjs.com/package/tesseract.js/v/5.1.1) | `libs/tesseract.min.js` 和 `libs/worker.min.js` | [Apache-2.0](extension/licenses/tesseract.js.txt) |
| Tesseract.js Core | [tesseract.js-core 5.1.0](https://www.npmjs.com/package/tesseract.js-core/v/5.1.0) | `libs/tesseract-core-simd-lstm.wasm.js` | [Apache-2.0](extension/licenses/tesseract.js-core.txt) |
| 简体中文及英文识别数据 | [tessdata_fast](https://github.com/tesseract-ocr/tessdata_fast) | `lang/chi_sim.traineddata` 和 `lang/eng.traineddata` | [Apache-2.0](extension/licenses/tessdata_fast.txt) |

Tesseract.js 的发行文件还附有 [主程序声明](extension/libs/tesseract.min.js.LICENSE.txt) 与 [Worker 声明](extension/libs/worker.min.js.LICENSE.txt)。本目录保留了这些声明。语言包按文件校验，未绑定上游分支的后续改动。

开发测试使用的 [Playwright](https://github.com/microsoft/playwright) 由 npm 安装，版本见 [package-lock.json](package-lock.json)。它不进入扩展运行包。

上述许可仅适用于各自的第三方组件。
