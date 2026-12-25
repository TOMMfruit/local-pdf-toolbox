# 本地 PDF 工具箱

一个在浏览器中运行的文档处理工具箱，涵盖 PDF 与常见 Office 文档的转换、合并、拆分、压缩、OCR、编辑、签名、加密解密和 AI 辅助。项目无需后端服务，打开即可使用。

**在线体验：** <https://tommfruit.github.io/local-pdf-toolbox/>

> 默认在本地浏览器处理文件，无需注册账号。OCR 首次使用时从 CDN 加载引擎与语言包；启用 AI 功能时，提取的文本会发送到你自己配置的模型接口。

![本地 PDF 工具箱界面预览](docs/preview.png)

## 功能概览

### 转换为 PDF

- 图片、Word（`.docx` / `.doc`）、Excel、PowerPoint、TXT、RTF、OpenDocument、CSV、EPUB、HTML 与 ZIP 转 PDF
- 图片格式支持 JPG、PNG、WebP、GIF、BMP、TIFF、HEIC、AVIF
- Word 转换提供页面尺寸、页边距、表格、图片与分页的版式渲染；旧版 `.doc` 支持文本级解析
- Excel 网格与 PPT 形状绘制，支持宽表跨页与基础样式

### 从 PDF 转换

- PDF 转 Word、Excel、PPT、JPG、PNG、纯文本
- PDF/A-1b 元数据输出
- 按页或范围导出，图片结果可打包为 ZIP

### 整理与优化

- 合并、拆分、删除页面、提取页面、拖拽排序、旋转、裁剪
- 添加页码、文字水印、扁平化
- 图片型 PDF 压缩、扫描增强
- 内置阅读器，支持缩放、翻页与全文搜索
- Tesseract OCR：中英日等多语言识别、可搜索 PDF 与文本导出

### 编辑与安全

- 可视化编辑文字、图片、批注与手写签名
- 表单读取、填写与扁平化
- 密码保护、权限设置与解密（RC4 / AES 标准加密）
- 单文件 HTML 分享页
- 涂黑遮盖：适合在页面图像层面隐藏信息；底层文字流仍可能留在 PDF 中，需要彻底移除时请先栅格化再导出

### AI 辅助

- 本地算法：抽取式摘要、关键词、检索问答、翻译辅助、练习生成
- 可选接入任意 OpenAI 兼容端点（如本地 Ollama、vLLM、LM Studio 或在线模型服务）
- 接口地址、模型名与密钥仅保存在当前浏览器的 `localStorage`

## 快速开始

项目是纯静态前端，无需安装依赖或执行构建。

```bash
python -m http.server 8080
```

浏览器打开 `http://127.0.0.1:8080/`。Windows 也可以双击 `start.bat`。

也可以使用 Node：

```bash
npx serve .
```

PDF.js 的 worker 与本地文件读取需要 HTTP 环境，建议通过本地服务器访问，避免直接双击 `index.html`。

## 目录结构

```text
.
├── index.html              页面入口
├── start.bat               Windows 本地服务器启动脚本
├── css/style.css           界面样式
├── js/
│   ├── core.js             文件 IO、下载、PDF.js 绑定与通用工具
│   ├── pdfops.js           合并、拆分、旋转、裁剪、页码、水印、加密解密、PDF/A、表单
│   ├── docxrender.js       Word 版式渲染与分页
│   ├── docparse.js         旧版 .doc：OLE2 / Word FIB / Piece Table 文本解析
│   ├── office.js           Office 渲染与 DOCX/XLSX/PPTX 生成
│   ├── editor.js           PDF 可视化编辑工作台
│   ├── ai.js               摘要、检索、翻译、出题与 LLM 客户端
│   ├── tools.js            工具注册表及各工具实现
│   └── app.js              路由、首页、工具流程和交互
├── vendor/                 随仓库分发的第三方浏览器库及许可证
├── test-*.html             浏览器内自测页面
├── test-files/             合成测试样例
├── TESTING.md              测试页面说明与历史验证摘要
├── THIRD_PARTY_NOTICES.md  第三方组件与许可说明
└── LICENSE
```

## 测试

仓库保留了浏览器内自测页面，涵盖 PDF 基础能力、工具注册表、可视化工作台、表单、加密、OCR、Office 渲染、旧版 `.doc` 与 AI 辅助模块。发布前在 Edge 无头环境复跑 `test.html`：**25 项通过、0 项失败**。其余页面与开发阶段记录见 [TESTING.md](TESTING.md)。

```bash
python -m http.server 8080
# 依次打开 http://127.0.0.1:8080/test.html 等测试页面
```

## 已知限制

1. **OCR 需要联网**：Tesseract 引擎与语言包从 jsDelivr 动态加载，加载后可继续处理；离线环境可将文件放到 `vendor/` 并调整 `loadTesseract()` 的路径。
2. **Office 版式覆盖范围有限**：暂未完整支持 Word 分栏、艺术字、公式与浮动文本框，也未覆盖 Excel 图表、数据透视表及 PPT 动画、SmartArt、渐变填充。字体依赖本机安装。
3. **PDF 转 Word** 以文字、段落缩进、字号与分页为主，不保留原始字体和图文混排位置；扫描件 PDF 建议先 OCR。
4. **压缩** 对图片型 PDF 效果明显；矢量 PDF 栅格化后可能更大。
5. **表单中文字体**：AcroForm 字段通常沿用 PDF 内置西文字体，中文输入建议使用页面文字编辑功能。
6. **加密**：使用 pdf-lib 标准加密分支，支持 RC4-128 与 AES；尚未启用 AES-256。
7. **涂黑** 是页面上的视觉遮盖，不会物理删除底层文字流。
