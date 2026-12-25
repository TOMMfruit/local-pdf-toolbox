# 第三方组件与许可说明

本项目包含以下随仓库分发的第三方浏览器库。各组件继续适用其原始许可证；完整许可文本保存在 `vendor/licenses/`。

| 文件 | 组件 | 版本 | 许可证 | 上游 |
|---|---|---:|---|---|
| `vendor/cantoo-pdf-lib.min.js` | `@cantoo/pdf-lib`（pdf-lib 分支） | 源码未固定标注版本 | MIT | [cantoo-scribe/pdf-lib](https://github.com/cantoo-scribe/pdf-lib) |
| `vendor/docx-preview.min.js` | docx-preview | 0.3.3 | Apache-2.0 | [VolodymyrBaydalka/docxjs](https://github.com/VolodymyrBaydalka/docxjs) |
| `vendor/mammoth.browser.min.js` | Mammoth | 1.8.0 | BSD-2-Clause | [mwilliamson/mammoth.js](https://github.com/mwilliamson/mammoth.js) |
| `vendor/xlsx.full.min.js` | SheetJS Community Edition | 0.20.3 | Apache-2.0 | [SheetJS](https://sheetjs.com/) |
| `vendor/html2canvas.min.js` | html2canvas | 1.4.1 | MIT | [niklasvh/html2canvas](https://github.com/niklasvh/html2canvas) |
| `vendor/jspdf.umd.min.js` | jsPDF | 2.5.1 | MIT | [parallax/jsPDF](https://github.com/parallax/jsPDF) |
| `vendor/jszip.min.js` | JSZip | 3.10.1 | MIT / GPL-3.0 双许可；本项目选择 MIT | [Stuk/jszip](https://github.com/Stuk/jszip) |
| `vendor/pdf.min.js`、`vendor/pdf.worker.min.js` | PDF.js（pdfjs-dist legacy build） | 3.11.174 | Apache-2.0 | [mozilla/pdf.js](https://github.com/mozilla/pdf.js) |

说明：

- 除上述随仓库分发的组件外，OCR 在首次使用时从 CDN 加载 Tesseract 及对应语言包；这些文件不在本仓库内，使用前请同时遵守其各自许可。
- `cantoo-pdf-lib.min.js` 的许可证文本取自其公开发行包；由于仓库原文件未记录精确版本号，若你计划再分发或修改该文件，建议核对所用分支版本的发行记录。
