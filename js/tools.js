/* ============================================================
   tools.js — 工具注册表 + 实现
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';
  const T = {};
  const Pdf = () => SP.Pdf;
  const CATS = [
    { id: 'convert', name: '转换到 PDF', desc: '把图片、Office 文档与常见格式转换为 PDF' },
    { id: 'frompdf', name: '从 PDF 转换', desc: 'PDF 转 Word / Excel / PPT / 图片' },
    { id: 'organize', name: '组织与整理', desc: '合并、拆分、删除、排序、页码、水印' },
    { id: 'optimize', name: '优化与修复', desc: '压缩、OCR、扫描、阅读器' },
    { id: 'secure', name: '编辑与安全', desc: '编辑、签名、加密、解锁、涂黑、表单' },
    { id: 'ai', name: 'AI 辅助', desc: '摘要、问答、翻译与练习生成' },
  ];
  T.CATS = CATS;

  const rangeOpt = { key: 'pages', label: '页码范围', type: 'text', default: '', placeholder: '留空=全部，例：1-3,5,8-9' };

  /* ==========================================================
     1. 转换到 PDF
     ========================================================== */
  T.tools = [];

  const push = t => { T.tools.push(t); return t; };

  push({
    id: 'jpg-to-pdf', name: '图片转 PDF', cat: 'convert', icon: '🖼️',
    desc: 'JPG / PNG / WebP / GIF / BMP / TIFF 合成 PDF，可调页面尺寸与边距',
    accept: '.jpg,.jpeg,.png,.webp,.gif,.bmp,.tif,.tiff,.heic,.avif', multiple: true,
    options: [
      { key: 'pageSize', label: '页面尺寸', type: 'select', default: 'fit', choices: [{ v: 'fit', l: '按图片尺寸' }, { v: 'a4', l: 'A4 居中' }] },
      { key: 'orientation', label: 'A4 方向', type: 'select', default: 'auto', choices: [{ v: 'auto', l: '自动' }, { v: 'portrait', l: '纵向' }, { v: 'landscape', l: '横向' }] },
      { key: 'margin', label: '页边距 (pt)', type: 'number', default: 0, min: 0, max: 120 },
    ],
    async run(ctx) {
      const bytes = await Pdf().imagesToPdf(ctx.files, ctx.opts, ctx.onProgress);
      return { files: [{ name: '图片合成-' + SP.today() + '.pdf', blob: new Blob([bytes], { type: 'application/pdf' }) }], note: '已合成 ' + ctx.files.length + ' 张图片' };
    },
  });

  push({
    id: 'word-to-pdf', name: 'Word 转 PDF', cat: 'convert', icon: '📄',
    desc: '按 Word 原始版式渲染（页面尺寸/页边距/字体字号/表格/合并单元格/图片），支持 .doc',
    accept: '.docx,.doc', multiple: false,
    options: [
      { key: 'quality', label: '渲染清晰度', type: 'select', default: '2', choices: [
        { v: '1.5', l: '标准（快）' }, { v: '2', l: '高清（推荐）' }, { v: '3', l: '超清（慢，文件大）' },
      ] },
      { key: 'repeatHeader', label: '表格跨页重复表头（原文档设置 tblHeader 时 Word 才重复）', type: 'checkbox', default: false },
      { key: 'textLayer', label: '叠加可搜索文字层（仅英文可检索）', type: 'checkbox', default: false },
    ],
    async run(ctx) {
      const file = ctx.files[0];
      const buf = await SP.readArrayBuffer(file);
      const name = SP.stripExt(file.name);
      if (/\.doc$/i.test(file.name)) {
        // 旧版二进制 .doc：解析 OLE/Word97 结构后按文本流排版
        const blocks = await SP.DocParse.toBlocks(buf);
        if (!blocks.length) throw new Error('这个 .doc 无法提取到文本内容（可能是加密文档或特殊格式），建议另存为 .docx 后重试');
        const blob = await SP.Office.blocksToPdf(blocks, { title: name, margin: 56 });
        return {
          files: [{ name: name + '.pdf', blob }],
          note: '旧版 .doc 已按文字流还原（共 ' + blocks.length + ' 段）。要获得与 Word 完全一致的版式，请用 Word 另存为 .docx 后转换。',
        };
      }
      const { blob, pages, width, height } = await SP.DocxRender.toPdf(buf, {
        scale: parseFloat(ctx.opts.quality) || 2,
        repeatHeader: ctx.opts.repeatHeader !== false,
        textLayer: !!ctx.opts.textLayer,
        title: name,
        onProgress: ctx.onProgress,
      });
      return {
        files: [{ name: name + '.pdf', blob }],
        note: '按原始版式渲染 ' + pages + ' 页（' + Math.round(width * 0.75) + '×' + Math.round(height * 0.75) + 'pt）',
      };
    },
  });

  push({
    id: 'excel-to-pdf', name: 'Excel 转 PDF', cat: 'convert', icon: '📊',
    desc: '.xlsx / .xls 按原始列宽、合并单元格与数字格式渲染；.csv 按表格转换',
    accept: '.xlsx,.xls,.csv', multiple: false,
    options: [
      { key: 'orientation', label: '页面方向', type: 'select', default: 'auto', choices: [
        { v: 'auto', l: '自动（宽表横向）' }, { v: 'portrait', l: '纵向' }, { v: 'landscape', l: '横向' } ] },
      { key: 'margin', label: '页边距 (pt)', type: 'number', default: 28, min: 10, max: 80 },
    ],
    async run(ctx) {
      const file = ctx.files[0];
      const base = SP.stripExt(file.name);
      if (/\.csv$/i.test(file.name)) {
        const blob = await SP.Office.csvToPdf(await SP.readText(file), { title: base });
        return { files: [{ name: base + '.pdf', blob }] };
      }
      const r = await SP.Office.xlsxToPdf(file, {
        orientation: ctx.opts.orientation, margin: +ctx.opts.margin || 28, title: base,
      });
      return { files: [{ name: base + '.pdf', blob: r.blob }], note: '按原始网格渲染 ' + r.pages + ' 页' };
    },
  });

  push({
    id: 'ppt-to-pdf', name: 'PPT 转 PDF', cat: 'convert', icon: '📽️',
    desc: '.pptx 按原始版式渲染（幻灯片尺寸、形状位置、字号、颜色、图片、表格）',
    accept: '.pptx', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      if (/\.ppt$/i.test(file.name)) throw new Error('.ppt（97-2003）无法解析，请先另存为 .pptx');
      const r = await SP.Office.pptxToPdf(file, { title: SP.stripExt(file.name) });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob: r.blob }], note: '按原始版式渲染 ' + r.pages + ' 张幻灯片' };
    },
  });

  push({
    id: 'txt-to-pdf', name: 'TXT 转 PDF', cat: 'convert', icon: '📝',
    desc: '纯文本转 PDF，自动换行与分页',
    accept: '.txt,.md,.log', multiple: false,
    options: [
      { key: 'size', label: '字号 (pt)', type: 'number', default: 12, min: 8, max: 28 },
      { key: 'margin', label: '页边距 (pt)', type: 'number', default: 56, min: 20, max: 140 },
    ],
    async run(ctx) {
      const file = ctx.files[0];
      const text = await SP.readText(file);
      const blob = await SP.Office.textToPdf(text, { title: SP.stripExt(file.name), size: ctx.opts.size, margin: ctx.opts.margin });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  push({
    id: 'rtf-to-pdf', name: 'RTF 转 PDF', cat: 'convert', icon: '📃',
    desc: 'RTF 转 PDF（提取正文，忽略复杂样式）',
    accept: '.rtf', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const raw = await SP.readText(file);
      const text = rtfToText(raw);
      const blob = await SP.Office.textToPdf(text, { title: SP.stripExt(file.name) });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  function rtfToText(rtf) {
    return rtf
      .replace(/\\'([0-9a-f]{2})/gi, (m, h) => String.fromCharCode(parseInt(h, 16)))
      .replace(/\\u(-?\d+)\??/g, (m, n) => String.fromCharCode((parseInt(n, 10) + 65536) % 65536))
      .replace(/\\par[d]?/g, '\n')
      .replace(/\\tab/g, '\t')
      .replace(/\{\\\*[^{}]*\}/g, '')
      .replace(/\\[a-z]+-?\d*\s?/gi, '')
      .replace(/[{}]/g, '')
      .replace(/\n{3,}/g, '\n\n')
      .trim();
  }

  push({
    id: 'odt-to-pdf', name: 'OpenDocument 转 PDF', cat: 'convert', icon: '📘',
    desc: '.odt / .ods / .odp 转 PDF',
    accept: '.odt,.ods,.odp', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const blocks = await SP.Office.parseOdf(file);
      const blob = await SP.Office.blocksToPdf(blocks.length ? blocks : [{ text: '空文档' }], { title: SP.stripExt(file.name) });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  push({
    id: 'csv-to-pdf', name: 'CSV 转 PDF', cat: 'convert', icon: '🧾',
    desc: 'CSV / TSV 转带边框的 PDF 表格',
    accept: '.csv,.tsv', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const blob = await SP.Office.csvToPdf(await SP.readText(file), { title: SP.stripExt(file.name) });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  push({
    id: 'epub-to-pdf', name: 'EPUB 转 PDF', cat: 'convert', icon: '📚',
    desc: '电子书 EPUB 转 PDF（提取章节文字）',
    accept: '.epub', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const blocks = await SP.Office.parseEpub(file);
      if (!blocks.length) throw new Error('EPUB 中没有可提取的文本');
      const blob = await SP.Office.blocksToPdf(blocks, { title: SP.stripExt(file.name) });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  push({
    id: 'html-to-pdf', name: 'HTML 转 PDF', cat: 'convert', icon: '🌐',
    desc: '上传 .html 文件，按网页渲染效果转成 PDF',
    accept: '.html,.htm', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const html = await SP.readText(file);
      const blob = await SP.Office.htmlToPdf(html, { title: SP.stripExt(file.name) });
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  push({
    id: 'zip-to-pdf', name: 'ZIP 转 PDF', cat: 'convert', icon: '🗜️',
    desc: '压缩包内的图片/文本/TXT 批量合成一个 PDF',
    accept: '.zip', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const zip = await JSZip.loadAsync(await SP.readArrayBuffer(file));
      const entries = Object.keys(zip.files).filter(n => !zip.files[n].dir);
      const images = entries.filter(n => /\.(png|jpe?g|webp|gif|bmp)$/i.test(n)).sort();
      const texts = entries.filter(n => /\.(txt|md|csv)$/i.test(n)).sort();
      if (!images.length && !texts.length) throw new Error('压缩包里没有可转换的图片或文本');
      const blocks = [];
      for (const t of texts) {
        blocks.push({ text: t, style: 'h2' });
        const content = await zip.file(t).async('string');
        content.split(/\r?\n/).forEach(line => blocks.push({ text: line }));
      }
      if (images.length) {
        const doc = await Pdf().newDoc();
        for (const n of images) {
          const blob = await zip.file(n).async('blob');
          const f = new File([blob], n.split('/').pop(), { type: blob.type || 'image/png' });
          const { bytes, kind } = await SP.imageBytesForPdfLib(f);
          const img = kind === 'jpg' ? await doc.embedJpg(bytes) : await doc.embedPng(bytes);
          const page = doc.addPage([img.width, img.height]);
          page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
        }
        const imgBytes = await doc.save();
        const imgPdf = await Pdf().load(imgBytes);
        const textPdf = blocks.length
          ? await Pdf().load(new Uint8Array(await (await SP.Office.blocksToPdf(blocks)).arrayBuffer()))
          : null;
        const out = await Pdf().newDoc();
        if (textPdf) (await out.copyPages(textPdf, textPdf.getPageIndices())).forEach(p => out.addPage(p));
        (await out.copyPages(imgPdf, imgPdf.getPageIndices())).forEach(p => out.addPage(p));
        return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob: new Blob([await out.save()], { type: 'application/pdf' }) }], note: '合成 ' + (images.length + blocks.length) + ' 项内容' };
      }
      const blob = await SP.Office.blocksToPdf(blocks);
      return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob }] };
    },
  });

  push({
    id: 'pages-to-pdf', name: 'Pages 转 PDF', cat: 'convert', icon: '📑',
    desc: 'Apple Pages 文件转 PDF（提取内嵌预览与文字）',
    accept: '.pages', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const zip = await JSZip.loadAsync(await SP.readArrayBuffer(file));
      const preview = Object.keys(zip.files).find(n => /preview\.(jpe?g|png)$/i.test(n));
      if (preview) {
        const blob = await zip.file(preview).async('blob');
        const f = new File([blob], 'p.jpg', { type: 'image/jpeg' });
        const bytes = await Pdf().imagesToPdf([f], { pageSize: 'a4' });
        return { files: [{ name: SP.stripExt(file.name) + '.pdf', blob: new Blob([bytes], { type: 'application/pdf' }) }], note: '使用 Pages 内嵌预览图（保真）' };
      }
      throw new Error('该 .pages 文件没有内嵌预览图，无法解析');
    },
  });

  /* ==========================================================
     2. 从 PDF 转换
     ========================================================== */
  push({
    id: 'pdf-to-word', name: 'PDF 转 Word', cat: 'frompdf', icon: '📝',
    desc: '提取文字生成可编辑 .docx（保留分页与段落）',
    accept: '.pdf', multiple: false,
    options: [
      rangeOpt,
      { key: 'pageLabels', label: '保留“第 N 页”标记', type: 'checkbox', default: true },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const pdfDoc = await SP.openPdf(bytes);
      const total = pdfDoc.numPages;
      const idx = SP.parseRanges(ctx.opts.pages, total);
      const pages = await SP.extractPdfLines(pdfDoc, ctx.onProgress);
      const picked = idx ? idx.map(i => pages[i]) : pages;
      const blob = await SP.Office.pdfPagesToDocx(picked, { title: SP.stripExt(ctx.files[0].name), keepPageLabels: ctx.opts.pageLabels !== false });
      pdfDoc.destroy && pdfDoc.destroy();
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '.docx', blob }], note: '转换 ' + picked.length + ' 页' };
    },
  });

  push({
    id: 'pdf-to-excel', name: 'PDF 转 Excel', cat: 'frompdf', icon: '📊',
    desc: '把文本按列拆分，每页一个工作表',
    accept: '.pdf', multiple: false,
    options: [rangeOpt],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const pdfDoc = await SP.openPdf(bytes);
      const idx = SP.parseRanges(ctx.opts.pages, pdfDoc.numPages);
      const pages = await SP.extractPdfLines(pdfDoc, ctx.onProgress);
      const picked = idx ? idx.map(i => pages[i]) : pages;
      const blob = await SP.Office.pdfPagesToXlsx(picked);
      pdfDoc.destroy && pdfDoc.destroy();
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '.xlsx', blob }] };
    },
  });

  push({
    id: 'pdf-to-ppt', name: 'PDF 转 PPT', cat: 'frompdf', icon: '📽️',
    desc: '每页转成一张幻灯片（页面图 + 提取的要点文本）',
    accept: '.pdf', multiple: false,
    options: [{ key: 'scale', label: '清晰度', type: 'range', min: 1, max: 3, step: 0.1, default: 1.6 }],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const pdfDoc = await SP.openPdf(bytes);
      const lines = await SP.extractPdfLines(pdfDoc);
      const slides = [];
      for (let i = 0; i < pdfDoc.numPages; i++) {
        const { canvas } = await SP.renderPdfPage(pdfDoc, i + 1, { scale: ctx.opts.scale });
        const blob = await SP.canvasToBlob(canvas, 'image/jpeg', 0.9);
        slides.push({
          title: lines[i] && lines[i].lines.length ? lines[i].lines[0].slice(0, 60) : '第 ' + (i + 1) + ' 页',
          lines: (lines[i] ? lines[i].lines.slice(1, 9) : []),
          image: { bytes: new Uint8Array(await blob.arrayBuffer()), ext: 'jpeg', w: canvas.width, h: canvas.height },
        });
        ctx.onProgress((i + 1) / pdfDoc.numPages);
      }
      const blob = await SP.Office.pptx(slides);
      pdfDoc.destroy && pdfDoc.destroy();
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '.pptx', blob }] };
    },
  });

  push({
    id: 'pdf-to-jpg', name: 'PDF 转 JPG', cat: 'frompdf', icon: '🖼️',
    desc: '每页导出为 JPG 图片，可打包下载',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'scale', label: '分辨率倍数', type: 'range', min: 1, max: 4, step: 0.5, default: 2 },
      { key: 'quality', label: '画质', type: 'range', min: 30, max: 100, default: 92 },
      { key: 'zip', label: '打包为 ZIP', type: 'checkbox', default: true },
      rangeOpt,
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const pdfDoc = await SP.openPdf(bytes);
      const idx = SP.parseRanges(ctx.opts.pages, pdfDoc.numPages);
      const targets = idx || Array.from({ length: pdfDoc.numPages }, (_, i) => i);
      const files = [];
      for (let i = 0; i < targets.length; i++) {
        const { canvas } = await SP.renderPdfPage(pdfDoc, targets[i] + 1, { scale: ctx.opts.scale });
        const blob = await SP.canvasToBlob(canvas, 'image/jpeg', ctx.opts.quality / 100);
        files.push({ name: SP.stripExt(ctx.files[0].name) + '-第' + (targets[i] + 1) + '页.jpg', blob });
        ctx.onProgress((i + 1) / targets.length);
      }
      pdfDoc.destroy && pdfDoc.destroy();
      if (ctx.opts.zip && files.length > 1) {
        const zip = await SP.zipFiles(files, 'images.zip');
        return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-JPG.zip', blob: zip }], extra: files, note: '共 ' + files.length + ' 张（ZIP 内含全部图片）' };
      }
      return { files };
    },
  });

  push({
    id: 'pdf-to-png', name: 'PDF 转 PNG', cat: 'frompdf', icon: '🖼️',
    desc: '无损 PNG 导出，适合设计稿与图表',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'scale', label: '分辨率倍数', type: 'range', min: 1, max: 4, step: 0.5, default: 2 },
      { key: 'zip', label: '打包为 ZIP', type: 'checkbox', default: true },
      rangeOpt,
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const pdfDoc = await SP.openPdf(bytes);
      const idx = SP.parseRanges(ctx.opts.pages, pdfDoc.numPages);
      const targets = idx || Array.from({ length: pdfDoc.numPages }, (_, i) => i);
      const files = [];
      for (let i = 0; i < targets.length; i++) {
        const { canvas } = await SP.renderPdfPage(pdfDoc, targets[i] + 1, { scale: ctx.opts.scale });
        const blob = await SP.canvasToBlob(canvas, 'image/png');
        files.push({ name: SP.stripExt(ctx.files[0].name) + '-第' + (targets[i] + 1) + '页.png', blob });
        ctx.onProgress((i + 1) / targets.length);
      }
      pdfDoc.destroy && pdfDoc.destroy();
      if (ctx.opts.zip && files.length > 1) {
        const zip = await SP.zipFiles(files, 'images.zip');
        return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-PNG.zip', blob: zip }], extra: files };
      }
      return { files };
    },
  });

  push({
    id: 'pdf-to-text', name: 'PDF 转文本', cat: 'frompdf', icon: '🔤',
    desc: '提取全部文字为 .txt（含分页标记）',
    accept: '.pdf', multiple: false,
    options: [{ key: 'markers', label: '保留分页标记', type: 'checkbox', default: true }],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const pdfDoc = await SP.openPdf(bytes);
      const pages = await SP.extractPdfText(pdfDoc, ctx.onProgress);
      const text = pages.map(p => (ctx.opts.markers ? '\n===== 第 ' + p.page + ' 页 =====\n' : '\n') + p.text).join('\n');
      pdfDoc.destroy && pdfDoc.destroy();
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '.txt', blob: new Blob([text], { type: 'text/plain;charset=utf-8' }) }] };
    },
  });

  push({
    id: 'pdf-to-pdfa', name: 'PDF 转 PDF/A', cat: 'frompdf', icon: '🏛️',
    desc: '输出 PDF/A-1b 兼容文档（含 XMP 元数据、版本与语言标记）',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'author', label: '作者', type: 'text', default: '' },
      { key: 'title', label: '标题', type: 'text', default: '' },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取 PDF');
      const out = await Pdf().toPdfA(doc, {
        title: ctx.opts.title || SP.stripExt(ctx.files[0].name),
        author: ctx.opts.author || 'Unknown',
        creator: 'Local PDF Toolbox',
      });
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-pdfa.pdf', blob: new Blob([out], { type: 'application/pdf' }) }], note: '已写入 PDF/A-1b 标识与 XMP 元数据' };
    },
  });

  push({
    id: 'pdf-converter', name: 'PDF 转换器', cat: 'frompdf', icon: '🔄',
    desc: '一站式：PDF ↔ Word / Excel / PPT / 图片 / 文本',
    accept: '.pdf,.docx,.xlsx,.pptx,.png,.jpg,.jpeg', multiple: false,
    options: [
      { key: 'target', label: '转换为', type: 'select', default: 'docx', choices: [
        { v: 'docx', l: 'Word (.docx)' }, { v: 'xlsx', l: 'Excel (.xlsx)' }, { v: 'pptx', l: 'PPT (.pptx)' },
        { v: 'jpg', l: 'JPG 图片' }, { v: 'png', l: 'PNG 图片' }, { v: 'txt', l: '纯文本' },
      ] },
    ],
    async run(ctx) {
      const id = { docx: 'pdf-to-word', xlsx: 'pdf-to-excel', pptx: 'pdf-to-ppt', jpg: 'pdf-to-jpg', png: 'pdf-to-png', txt: 'pdf-to-text' }[ctx.opts.target];
      const tool = T.tools.find(t => t.id === id);
      return tool.run(ctx);
    },
  });

  /* ==========================================================
     3. 组织与整理
     ========================================================== */
  push({
    id: 'merge-pdf', name: '合并 PDF', cat: 'organize', icon: '🧩',
    desc: '多个 PDF 合成一个，可拖动排序',
    accept: '.pdf', multiple: true,
    options: [{ key: 'bookmarks', label: '保留书签层级（尽力）', type: 'checkbox', default: false }],
    async run(ctx) {
      const bytes = await Pdf().merge(ctx.files, ctx.onProgress);
      return { files: [{ name: '合并-' + SP.today() + '.pdf', blob: new Blob([bytes], { type: 'application/pdf' }) }], note: '已合并 ' + ctx.files.length + ' 个文件' };
    },
  });

  push({
    id: 'split-pdf', name: '拆分 PDF', cat: 'organize', icon: '✂️',
    desc: '按固定页数拆分，或按页码范围自定义拆分',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'mode', label: '拆分方式', type: 'select', default: 'every', choices: [{ v: 'every', l: '每 N 页一份' }, { v: 'ranges', l: '按范围（逗号分隔多份）' }] },
      { key: 'every', label: '每份页数', type: 'number', default: 1, min: 1, max: 500 },
      { key: 'ranges', label: '自定义范围', type: 'text', default: '', placeholder: '1-3, 4-6, 7' },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const base = SP.stripExt(ctx.files[0].name);
      let parts = [];
      if (ctx.opts.mode === 'ranges') {
        const ranges = String(ctx.opts.ranges || '').split(/[,，]/).map(s => s.trim()).filter(Boolean);
        if (!ranges.length) throw new Error('请填写范围，例如 1-3,4-6');
        const parsed = ranges.map(r => ({ indices: SP.parseRanges(r, doc.getPageCount()) || [] }));
        parts = await Pdf().splitRanges(doc, parsed);
      } else {
        parts = await Pdf().splitEvery(doc, ctx.opts.every);
      }
      const files = parts.map((p, i) => ({
        name: base + '-第' + p.from + (p.to !== p.from ? '-' + p.to : '') + '页.pdf',
        blob: new Blob([p.bytes], { type: 'application/pdf' }),
      }));
      return { files, note: '拆成 ' + files.length + ' 个文件' };
    },
  });

  push({
    id: 'delete-pages', name: '删除页面', cat: 'organize', icon: '🗑️',
    desc: '点选要删除的页面（支持范围输入）',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'delete',
    options: [rangeOpt],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const del = SP.parseRanges(ctx.opts.pages, doc.getPageCount());
      if (!del || !del.length) throw new Error('请填写要删除的页码，或使用可视化工作台点选');
      const keep = doc.getPageIndices().filter(i => !del.includes(i));
      if (!keep.length) throw new Error('不能删除所有页面');
      const out = await Pdf().selectPages(doc, keep);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-已删页.pdf', blob: new Blob([out], { type: 'application/pdf' }) }], note: '删除 ' + del.length + ' 页，保留 ' + keep.length + ' 页' };
    },
  });

  push({
    id: 'extract-pages', name: '提取页面', cat: 'organize', icon: '📤',
    desc: '只保留指定页面，另存为新 PDF',
    accept: '.pdf', multiple: false,
    options: [rangeOpt, { key: 'separate', label: '每页单独导出', type: 'checkbox', default: false }],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const pick = SP.parseRanges(ctx.opts.pages, doc.getPageCount()) || doc.getPageIndices();
      const base = SP.stripExt(ctx.files[0].name);
      if (ctx.opts.separate) {
        const files = [];
        for (const i of pick) {
          const out = await Pdf().selectPages(doc, [i]);
          files.push({ name: base + '-第' + (i + 1) + '页.pdf', blob: new Blob([out], { type: 'application/pdf' }) });
        }
        return { files, note: '导出 ' + files.length + ' 个单页 PDF' };
      }
      const out = await Pdf().selectPages(doc, pick);
      return { files: [{ name: base + '-提取.pdf', blob: new Blob([out], { type: 'application/pdf' }) }], note: '提取 ' + pick.length + ' 页：' + SP.rangesToText(pick) };
    },
  });

  push({
    id: 'organize-pdf', name: '整理 PDF', cat: 'organize', icon: '🗂️',
    desc: '可视化拖拽排序、删除、旋转页面',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'organize',
    options: [],
    async run() { throw new Error('请使用可视化工作台'); },
  });

  push({
    id: 'rotate-pdf', name: '旋转 PDF', cat: 'organize', icon: '🔃',
    desc: '整篇或指定页旋转 90° / 180° / 270°',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'angle', label: '旋转角度', type: 'select', default: '90', choices: [{ v: '90', l: '顺时针 90°' }, { v: '180', l: '180°' }, { v: '270', l: '逆时针 90°' }] },
      rangeOpt,
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const idx = SP.parseRanges(ctx.opts.pages, doc.getPageCount());
      const out = await Pdf().rotate(doc, parseInt(ctx.opts.angle, 10), idx);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-旋转.pdf', blob: new Blob([out], { type: 'application/pdf' }) }] };
    },
  });

  push({
    id: 'crop-pdf', name: '裁剪 PDF', cat: 'organize', icon: '📐',
    desc: '拖拽框选保留区域，逐页裁剪',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'crop',
    options: [
      { key: 'margin', label: '四边统一裁切 (pt)', type: 'number', default: 0, min: 0, max: 300 },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const m = +ctx.opts.margin || 0;
      if (!m) throw new Error('请填写四边统一裁切边距；若要按区域裁剪，请使用「裁剪 PDF」的可视化工作台拖拽裁剪框');
      doc.getPages().forEach(p => {
        const { width, height } = p.getSize();
        const mb = p.getMediaBox();
        p.setCropBox(mb.x + m, mb.y + m, Math.max(10, width - 2 * m), Math.max(10, height - 2 * m));
      });
      const b = await Pdf().save(doc);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-裁剪.pdf', blob: new Blob([b], { type: 'application/pdf' }) }], note: '四边各裁掉 ' + m + 'pt' };
    },
  });

  push({
    id: 'add-page-numbers', name: '添加页码', cat: 'organize', icon: '🔢',
    desc: '九宫格位置、起始页码、自定义格式（支持中文）',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'position', label: '位置', type: 'select', default: 'bottom-center', choices: [
        { v: 'bottom-center', l: '页脚居中' }, { v: 'bottom-right', l: '页脚右' }, { v: 'bottom-left', l: '页脚左' },
        { v: 'top-center', l: '页眉居中' }, { v: 'top-right', l: '页眉右' }, { v: 'top-left', l: '页眉左' },
      ] },
      { key: 'format', label: '格式', type: 'text', default: '{n} / {total}', placeholder: '第 {n} 页，共 {total} 页' },
      { key: 'start', label: '起始页码', type: 'number', default: 1, min: 1 },
      { key: 'size', label: '字号', type: 'number', default: 11, min: 6, max: 40 },
      { key: 'margin', label: '边距', type: 'number', default: 28, min: 5, max: 120 },
      { key: 'color', label: '颜色', type: 'color', default: '#333333' },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const out = await Pdf().addPageNumbers(doc, {
        position: ctx.opts.position, format: ctx.opts.format, start: +ctx.opts.start,
        size: +ctx.opts.size, margin: +ctx.opts.margin, color: ctx.opts.color,
      }, ctx.onProgress);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-页码.pdf', blob: new Blob([out], { type: 'application/pdf' }) }] };
    },
  });

  push({
    id: 'watermark-pdf', name: '水印 PDF', cat: 'organize', icon: '💧',
    desc: '文字水印，支持平铺、角度、透明度（中文正常显示）',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'text', label: '水印文字', type: 'text', default: '机密 / CONFIDENTIAL' },
      { key: 'opacity', label: '透明度', type: 'range', min: 2, max: 100, default: 16 },
      { key: 'rotate', label: '旋转角度', type: 'range', min: -90, max: 90, default: -30 },
      { key: 'color', label: '颜色', type: 'color', default: '#ff3b30' },
      { key: 'tile', label: '平铺满页', type: 'checkbox', default: false },
      { key: 'size', label: '字号（0=自适应）', type: 'number', default: 0, min: 0, max: 200 },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const out = await Pdf().watermark(doc, {
        text: ctx.opts.text || 'CONFIDENTIAL', opacity: ctx.opts.opacity / 100,
        rotate: +ctx.opts.rotate, color: ctx.opts.color, tile: !!ctx.opts.tile, size: +ctx.opts.size,
      }, ctx.onProgress);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-水印.pdf', blob: new Blob([out], { type: 'application/pdf' }) }] };
    },
  });

  push({
    id: 'flatten-pdf', name: '扁平化 PDF', cat: 'organize', icon: '🧱',
    desc: '锁定表单与注释，防止二次修改',
    accept: '.pdf', multiple: false,
    options: [{ key: 'removeAnnots', label: '同时移除注释（链接/批注）', type: 'checkbox', default: true }],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const out = await Pdf().flatten(doc);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-扁平.pdf', blob: new Blob([out], { type: 'application/pdf' }) }] };
    },
  });

  /* ==========================================================
     4. 优化
     ========================================================== */
  push({
    id: 'compress-pdf', name: '压缩 PDF', cat: 'optimize', icon: '📉',
    desc: '重采样页面图片压缩体积，可指定目标大小',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'level', label: '压缩档位', type: 'select', default: 'balanced', choices: [
        { v: 'light', l: '轻度（清晰优先）' }, { v: 'balanced', l: '均衡（推荐）' }, { v: 'strong', l: '强力（最小体积）' },
      ] },
      { key: 'targetKB', label: '目标大小 (KB，0=保持原始大小)', type: 'number', default: 0, min: 0 },
    ],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const origSize = bytes.byteLength || bytes.length || 0;
      const presets = { light: { scale: 2.0, q: 0.85 }, balanced: { scale: 1.5, q: 0.7 }, strong: { scale: 1.1, q: 0.5 } };
      let { scale, q } = presets[ctx.opts.level] || presets.balanced;
      const target = (+ctx.opts.targetKB || 0) * 1024;
      let out = await Pdf().rasterize(bytes, { scale, quality: q }, ctx.onProgress);
      if (target > 0) {
        let guard = 0;
        while (out.length > target && guard++ < 8) {
          scale *= 0.8; q = Math.max(0.28, q * 0.85);
          out = await Pdf().rasterize(bytes, { scale, quality: q }, ctx.onProgress);
        }
      }
      return {
        files: [{ name: SP.stripExt(ctx.files[0].name) + '-压缩.pdf', blob: new Blob([out], { type: 'application/pdf' }) }],
        note: out.length < origSize
          ? '原始 ' + SP.fmtSize(origSize) + ' → ' + SP.fmtSize(out.length) + '（' + Math.max(0, Math.round((1 - out.length / origSize) * 100)) + '% 缩减）'
          : '原始 ' + SP.fmtSize(origSize) + ' → ' + SP.fmtSize(out.length) + '（文件本身已是矢量为主，重采样后反而变大；建议直接用原文件）',
      };
    },
  });

  push({
    id: 'pdf-ocr', name: 'OCR 文字识别', cat: 'optimize', icon: '🔍',
    desc: '识别扫描件文字，生成可搜索 PDF + 纯文本',
    accept: '.pdf,.png,.jpg,.jpeg', multiple: false,
    options: [
      { key: 'lang', label: '识别语言', type: 'select', default: 'chi_sim+eng', choices: [
        { v: 'chi_sim+eng', l: '中文简体 + 英文' }, { v: 'eng', l: '仅英文' }, { v: 'chi_tra+eng', l: '中文繁体 + 英文' }, { v: 'jpn+eng', l: '日文 + 英文' },
      ] },
      { key: 'searchablePdf', label: '生成可搜索 PDF（图片+隐藏文本层）', type: 'checkbox', default: true },
      rangeOpt,
    ],
    async run(ctx) {
      const Tesseract = await loadTesseract();
      const file = ctx.files[0];
      const isPdf = /\.pdf$/i.test(file.name);
      const bytes = await SP.readArrayBuffer(file);
      const pdfDoc = isPdf ? await SP.openPdf(bytes) : null;
      const total = isPdf ? pdfDoc.numPages : 1;
      const idx = isPdf ? (SP.parseRanges(ctx.opts.pages, total) || pdfDoc.getPageIndices()) : [0];

      const worker = await Tesseract.createWorker(ctx.opts.lang, 1, {
        logger: m => { if (m.progress != null) ctx.onProgress(m.progress, m.status || '识别中'); },
      });

      const textOut = [];
      const doc = await Pdf().newDoc();
      for (let n = 0; n < idx.length; n++) {
        let canvas;
        if (isPdf) {
          canvas = (await SP.renderPdfPage(pdfDoc, idx[n] + 1, { scale: 2 })).canvas;
        } else {
          const img = await SP.loadImageFile(file);
          canvas = document.createElement('canvas');
          canvas.width = img.naturalWidth; canvas.height = img.naturalHeight;
          canvas.getContext('2d').drawImage(img, 0, 0);
        }
        const { data } = await worker.recognize(canvas);
        textOut.push('===== ' + (isPdf ? '第 ' + (idx[n] + 1) + ' 页' : '图片') + ' =====\n' + data.text);
        if (ctx.opts.searchablePdf) {
          const blob = await SP.canvasToBlob(canvas, 'image/jpeg', 0.85);
          const img = await doc.embedJpg(new Uint8Array(await blob.arrayBuffer()));
          const page = doc.addPage([img.width / 2, img.height / 2]);
          page.drawImage(img, { x: 0, y: 0, width: img.width / 2, height: img.height / 2 });
          // 隐藏文本层（仅 Latin，可被搜索/复制）
          const lines = (data.lines || []).filter(l => l.text && l.text.trim());
          const scale = 0.5;
          for (const line of lines) {
            const txt = line.text.replace(/[^\x20-\x7E]/g, '').trim();
            if (!txt) continue;
            const b = line.bbox;
            const x = b.x0 * scale;
            const y = (img.height - b.y1) * scale;
            const size = Math.max(4, Math.min(30, (b.y1 - b.y0) * scale * 0.85));
            try {
              await Pdf().drawTextOnPage(doc, page, txt, { x, y, size, color: '#000000', opacity: 0.01 });
            } catch (e) { /* 忽略单行 */ }
          }
        }
        ctx.onProgress((n + 1) / idx.length, '已完成第 ' + (n + 1) + '/' + idx.length + ' 页');
      }
      await worker.terminate();
      pdfDoc && pdfDoc.destroy && pdfDoc.destroy();

      const files = [];
      if (ctx.opts.searchablePdf) {
        files.push({ name: SP.stripExt(file.name) + '-OCR.pdf', blob: new Blob([await doc.save()], { type: 'application/pdf' }) });
      }
      files.push({ name: SP.stripExt(file.name) + '-OCR.txt', blob: new Blob([textOut.join('\n')], { type: 'text/plain;charset=utf-8' }) });
      return { files, note: '识别 ' + idx.length + ' 页' };
    },
  });

  async function loadTesseract() {
    if (window.Tesseract) return window.Tesseract;
    await new Promise((res, rej) => {
      const s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
      s.onload = res;
      s.onerror = () => rej(new Error('无法加载 OCR 引擎（需要网络访问 CDN）。请联网后重试。'));
      document.head.appendChild(s);
    });
    return window.Tesseract;
  }

  push({
    id: 'pdf-scanner', name: '扫描增强', cat: 'optimize', icon: '📷',
    desc: '图片转“扫描件”风格 PDF：灰度、自动对比、去除阴影',
    accept: '.png,.jpg,.jpeg,.webp,.bmp', multiple: true,
    options: [
      { key: 'mode', label: '效果', type: 'select', default: 'scan', choices: [
        { v: 'scan', l: '黑白扫描（文字）' }, { v: 'gray', l: '灰度增强' }, { v: 'color', l: '彩色增强' },
      ] },
      { key: 'contrast', label: '对比度', type: 'range', min: 0, max: 100, default: 35 },
      { key: 'pageSize', label: '页面', type: 'select', default: 'a4', choices: [{ v: 'a4', l: 'A4' }, { v: 'fit', l: '按图片' }] },
    ],
    async run(ctx) {
      const doc = await Pdf().newDoc();
      const c = +ctx.opts.contrast / 100;
      for (let i = 0; i < ctx.files.length; i++) {
        const img = await SP.loadImageFile(ctx.files[i]);
        const canvas = document.createElement('canvas');
        canvas.width = img.naturalWidth; canvas.height = img.naturalHeight;
        const g = canvas.getContext('2d');
        g.drawImage(img, 0, 0);
        const data = g.getImageData(0, 0, canvas.width, canvas.height);
        const d = data.data;
        for (let p = 0; p < d.length; p += 4) {
          let r = d[p], gg = d[p + 1], b = d[p + 2];
          let lum = 0.299 * r + 0.587 * gg + 0.114 * b;
          if (ctx.opts.mode === 'scan') {
            lum = (lum - 128) * (1 + c * 2) + 128;
            lum = lum > 150 ? 255 : (lum < 60 ? 0 : lum);
            d[p] = d[p + 1] = d[p + 2] = lum;
          } else if (ctx.opts.mode === 'gray') {
            lum = (lum - 128) * (1 + c) + 128;
            d[p] = d[p + 1] = d[p + 2] = Math.max(0, Math.min(255, lum));
          } else {
            d[p] = Math.max(0, Math.min(255, (r - 128) * (1 + c) + 128));
            d[p + 1] = Math.max(0, Math.min(255, (gg - 128) * (1 + c) + 128));
            d[p + 2] = Math.max(0, Math.min(255, (b - 128) * (1 + c) + 128));
          }
        }
        g.putImageData(data, 0, 0);
        const blob = await SP.canvasToBlob(canvas, 'image/jpeg', 0.88);
        const emb = await doc.embedJpg(new Uint8Array(await blob.arrayBuffer()));
        let W, H;
        if (ctx.opts.pageSize === 'a4') {
          const portrait = canvas.height >= canvas.width;
          W = portrait ? 595.28 : 841.89; H = portrait ? 841.89 : 595.28;
          const page = doc.addPage([W, H]);
          const s = Math.min((W - 40) / canvas.width, (H - 40) / canvas.height);
          page.drawImage(emb, { x: (W - canvas.width * s) / 2, y: (H - canvas.height * s) / 2, width: canvas.width * s, height: canvas.height * s });
        } else {
          W = canvas.width; H = canvas.height;
          const page = doc.addPage([W, H]);
          page.drawImage(emb, { x: 0, y: 0, width: W, height: H });
        }
        ctx.onProgress((i + 1) / ctx.files.length);
      }
      return { files: [{ name: '扫描件-' + SP.today() + '.pdf', blob: new Blob([await doc.save()], { type: 'application/pdf' }) }] };
    },
  });

  push({
    id: 'pdf-reader', name: 'PDF 阅读器', cat: 'optimize', icon: '👓',
    desc: '内置阅读器：缩放、翻页、全文搜索',
    accept: '.pdf', multiple: false, ui: 'reader',
    options: [],
    async run() { throw new Error('请使用阅读器界面'); },
  });

  /* ==========================================================
     5. 编辑与安全
     ========================================================== */
  push({
    id: 'edit-pdf', name: '编辑 PDF', cat: 'secure', icon: '✏️',
    desc: '在页面上添加文字、图片、形状并进行标注',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'edit',
    options: [],
    async run() { throw new Error('请使用可视化编辑器'); },
  });

  push({
    id: 'pdf-annotator', name: 'PDF 批注', cat: 'secure', icon: '🖍️',
    desc: '高亮、下划线、色块、矩形框与文字批注',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'annotate',
    options: [],
    async run() { throw new Error('请使用批注工作台'); },
  });

  push({
    id: 'sign-pdf', name: '签署 PDF', cat: 'secure', icon: '✍️',
    desc: '手写签名、签章、日期戳，可多页放置',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'sign',
    options: [],
    async run() { throw new Error('请使用签名工作台'); },
  });

  push({
    id: 'redact-pdf', name: '涂黑 PDF', cat: 'secure', icon: '⬛',
    desc: '拖拽遮盖敏感信息（覆盖后不可见）',
    accept: '.pdf', multiple: false, ui: 'workbench', mode: 'redact',
    options: [],
    async run() { throw new Error('请使用涂黑工作台'); },
  });

  push({
    id: 'protect-pdf', name: '保护 PDF', cat: 'secure', icon: '🔒',
    desc: '设置打开密码与权限（打印/复制/修改）',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'userPassword', label: '打开密码（用户密码）', type: 'text', default: '' },
      { key: 'ownerPassword', label: '权限密码（可选）', type: 'text', default: '' },
      { key: 'allowPrint', label: '允许打印', type: 'checkbox', default: true },
      { key: 'allowCopy', label: '允许复制文本', type: 'checkbox', default: false },
      { key: 'allowModify', label: '允许修改', type: 'checkbox', default: false },
    ],
    async run(ctx) {
      if (!ctx.opts.userPassword) throw new Error('请填写打开密码');
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const { doc, error } = await Pdf().tryLoad(bytes);
      if (!doc) throw new Error(error || '无法读取');
      const out = await Pdf().protect(doc, {
        userPassword: ctx.opts.userPassword,
        ownerPassword: ctx.opts.ownerPassword || ctx.opts.userPassword,
        permissions: {
          printing: ctx.opts.allowPrint ? 'highResolution' : false,
          copying: !!ctx.opts.allowCopy,
          modifying: !!ctx.opts.allowModify,
          annotating: !!ctx.opts.allowModify,
          fillingForms: !!ctx.opts.allowModify,
        },
      });
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-加密.pdf', blob: new Blob([out], { type: 'application/pdf' }) }], note: '已使用 AES/RC4 标准加密写入密码' };
    },
  });

  push({
    id: 'unlock-pdf', name: '解锁 PDF', cat: 'secure', icon: '🔓',
    desc: '移除打开密码或权限限制，得到无密码 PDF',
    accept: '.pdf', multiple: false,
    options: [{ key: 'password', label: '当前打开密码（如无则留空）', type: 'text', default: '' }],
    async run(ctx) {
      const bytes = await SP.readArrayBuffer(ctx.files[0]);
      const out = await Pdf().unlock(bytes, ctx.opts.password || undefined);
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-已解锁.pdf', blob: new Blob([out], { type: 'application/pdf' }) }] };
    },
  });

  push({
    id: 'pdf-form-filler', name: '填写 PDF 表单', cat: 'secure', icon: '📋',
    desc: '读取 AcroForm 字段并填写，可扁平化锁定',
    accept: '.pdf', multiple: false, ui: 'form',
    options: [],
    async run() { throw new Error('请使用表单填写界面'); },
  });

  push({
    id: 'embed-pdf', name: '嵌入 PDF', cat: 'secure', icon: '🧷',
    desc: '生成 iframe 嵌入代码与单文件 HTML',
    accept: '.pdf', multiple: false,
    options: [],
    async run(ctx) {
      const file = ctx.files[0];
      const dataUrl = await SP.readDataURL(file);
      const html = '<!DOCTYPE html><html><head><meta charset="utf-8"><title>' + SP.escapeHtml(SP.stripExt(file.name)) +
        '</title><style>html,body{margin:0;height:100%}iframe{width:100%;height:100%;border:0}</style></head><body>' +
        '<iframe src="' + dataUrl + '" title="' + SP.escapeHtml(file.name) + '"></iframe></body></html>';
      const snippet = '<iframe src="' + dataUrl.slice(0, 64) + '..." width="100%" height="720" title="pdf"></iframe>';
      return {
        files: [
          { name: SP.stripExt(file.name) + '-嵌入.html', blob: new Blob([html], { type: 'text/html' }) },
          { name: SP.stripExt(file.name) + '-嵌入代码.txt', blob: new Blob(['<!-- 直接使用（data URL 已内嵌，离线可用） -->\n' + snippet + '\n\n<!-- 或上传到任意静态主机后： -->\n<iframe src="your-file.pdf" width="100%" height="720"></iframe>\n'], { type: 'text/plain;charset=utf-8' }) },
        ],
      };
    },
  });

  push({
    id: 'share-document', name: '分享文档', cat: 'secure', icon: '🔗',
    desc: '生成自包含 HTML 分享页（可离线打开或上传到任意静态站点）',
    accept: '.pdf', multiple: false,
    options: [{ key: 'title', label: '分享标题', type: 'text', default: '' }],
    async run(ctx) {
      const file = ctx.files[0];
      const dataUrl = await SP.readDataURL(file);
      const title = ctx.opts.title || SP.stripExt(file.name);
      const html = `<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>${SP.escapeHtml(title)}</title>
<style>body{margin:0;font-family:system-ui,"Microsoft YaHei";background:#f5f6f8}
header{padding:14px 20px;background:#fff;border-bottom:1px solid #e6e8ec;display:flex;align-items:center;gap:12px}
h1{font-size:16px;margin:0;flex:1}iframe{display:block;width:100%;height:calc(100vh - 56px);border:0;background:#fff}</style></head>
<body><header><h1>${SP.escapeHtml(title)}</h1><a href="${dataUrl}" download="${SP.escapeHtml(file.name)}">下载 PDF</a></header>
<iframe src="${dataUrl}"></iframe></body></html>`;
      return { files: [{ name: SP.stripExt(file.name) + '-分享页.html', blob: new Blob([html], { type: 'text/html' }) }], note: '单文件 HTML，可直接发给别人离线打开' };
    },
  });

  /* ==========================================================
     6. AI 工具
     ========================================================== */
  async function pdfText(ctx) {
    const bytes = await SP.readArrayBuffer(ctx.files[0]);
    const pdfDoc = await SP.openPdf(bytes);
    const pages = await SP.extractPdfText(pdfDoc, ctx.onProgress);
    pdfDoc.destroy && pdfDoc.destroy();
    return pages.map(p => p.text).join('\n');
  }

  push({
    id: 'ai-pdf', name: 'AI PDF 摘要', cat: 'ai', icon: '✨',
    desc: '一键生成要点摘要（离线 TextRank，可接入自己的大模型）',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'count', label: '要点数量', type: 'number', default: 6, min: 3, max: 20 },
      { key: 'engine', label: '引擎', type: 'select', default: 'auto', choices: [{ v: 'auto', l: '自动（有 LLM 用 LLM）' }, { v: 'local', l: '本地算法' }, { v: 'llm', l: '使用已配置的大模型' }] },
    ],
    async run(ctx) {
      const text = await pdfText(ctx);
      if (!text.trim()) throw new Error('没有可提取的文本（扫描件请先用 OCR）');
      let summary, engine;
      if (ctx.opts.engine !== 'local' && SP.AI.hasLLM()) {
        const llm = await SP.AI.summarizeWithLLM(text);
        summary = llm.split('\n').filter(Boolean);
        engine = 'LLM';
      } else {
        summary = SP.AI.summarize(text, { sentences: +ctx.opts.count });
        engine = '本地 TextRank';
      }
      const kw = SP.AI.keywords(text, 12);
      const out = [
        '文档：' + ctx.files[0].name,
        '引擎：' + engine,
        '字数：约 ' + text.length + ' 字',
        '',
        '一、要点摘要',
        ...summary.map((s, i) => (i + 1) + '. ' + s),
        '',
        '二、关键词',
        kw.map(k => k.word).join('、'),
        '',
        '三、全文预览（前 2000 字）',
        text.slice(0, 2000),
      ].join('\n');
      const blob = new Blob([out], { type: 'text/plain;charset=utf-8' });
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-摘要.txt', blob }], note: '引擎：' + engine };
    },
  });

  push({
    id: 'pdf-summarizer', name: 'PDF 总结', cat: 'ai', icon: '📌',
    desc: '生成结构化总结 PDF（要点 + 关键词 + 原文摘录）',
    accept: '.pdf', multiple: false,
    options: [{ key: 'count', label: '要点数量', type: 'number', default: 8, min: 3, max: 24 }],
    async run(ctx) {
      const text = await pdfText(ctx);
      if (!text.trim()) throw new Error('没有可提取的文本（扫描件请先用 OCR）');
      const summary = SP.AI.summarize(text, { sentences: +ctx.opts.count });
      const kw = SP.AI.keywords(text, 10).map(k => k.word);
      const blocks = [
        { text: '文档总结：' + SP.stripExt(ctx.files[0].name), style: 'h1' },
        { text: '生成时间：' + new Date().toLocaleString('zh-CN'), style: 'p', size: 10 },
        { text: '一、核心要点', style: 'h2' },
        ...summary.map((s, i) => ({ text: (i + 1) + '. ' + s, style: 'p' })),
        { text: '二、关键词', style: 'h2' },
        { text: kw.join('  ·  '), style: 'p' },
        { text: '三、原文节选', style: 'h2' },
        ...text.slice(0, 3000).split(/\n+/).slice(0, 60).map(l => ({ text: l, style: 'p', size: 10 })),
      ];
      const blob = await SP.Office.blocksToPdf(blocks, { title: '总结' });
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-总结.pdf', blob }] };
    },
  });

  push({
    id: 'chat-pdf', name: '与 PDF 对话', cat: 'ai', icon: '💬',
    desc: '针对文档内容提问：本地检索 + 可选大模型',
    accept: '.pdf', multiple: false, ui: 'chat',
    options: [],
    async run() { throw new Error('请使用对话界面'); },
  });

  push({
    id: 'translate-pdf', name: '翻译 PDF', cat: 'ai', icon: '🌍',
    desc: '整篇翻译并输出双语/单语 PDF',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'target', label: '目标语言', type: 'select', default: '中文', choices: [{ v: '中文', l: '中文' }, { v: '英文', l: '英文' }, { v: '日文', l: '日文' }, { v: '韩文', l: '韩文' }, { v: '法文', l: '法文' }, { v: '德文', l: '德文' }, { v: '西班牙文', l: '西班牙文' }] },
      { key: 'mode', label: '输出', type: 'select', default: 'both', choices: [{ v: 'both', l: '双语对照' }, { v: 'only', l: '仅译文' }] },
    ],
    async run(ctx) {
      const text = await pdfText(ctx);
      if (!text.trim()) throw new Error('没有可提取的文本');
      const chunks = [];
      const paras = text.split(/\n{2,}/).filter(p => p.trim());
      let buf = '';
      for (const p of paras) {
        if ((buf + p).length > 3000) { chunks.push(buf); buf = ''; }
        buf += p + '\n\n';
      }
      if (buf.trim()) chunks.push(buf);
      const blocks = [{ text: '翻译结果（目标语言：' + ctx.opts.target + '）', style: 'h1' }];
      for (let i = 0; i < chunks.length; i++) {
        ctx.onProgress((i + 1) / chunks.length, '翻译中 ' + (i + 1) + '/' + chunks.length);
        const r = await SP.AI.translate(chunks[i], ctx.opts.target);
        if (ctx.opts.mode === 'both') {
          blocks.push({ text: chunks[i].trim(), style: 'p', size: 10, color: '#666666' });
          blocks.push({ text: r.text.trim(), style: 'p' });
        } else {
          blocks.push({ text: r.text.trim(), style: 'p' });
        }
      }
      const blob = await SP.Office.blocksToPdf(blocks, { title: '译文' });
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-译文.pdf', blob }], note: '翻译引擎：' + (SP.AI.hasLLM() ? 'LLM' : '浏览器/本地') };
    },
  });

  push({
    id: 'question-generator', name: '生成习题', cat: 'ai', icon: '❓',
    desc: '从文档自动生成选择题（含答案解析）+ PDF',
    accept: '.pdf', multiple: false,
    options: [
      { key: 'count', label: '题目数量', type: 'number', default: 8, min: 1, max: 30 },
      { key: 'format', label: '输出格式', type: 'select', default: 'pdf', choices: [{ v: 'pdf', l: 'PDF' }, { v: 'txt', l: '纯文本' }] },
    ],
    async run(ctx) {
      const text = await pdfText(ctx);
      const items = SP.AI.generateQuiz(text, +ctx.opts.count);
      if (!items.length) throw new Error('文本不足，无法出题');
      const lines = [];
      items.forEach((q, i) => {
        lines.push((i + 1) + '. ' + q.question);
        q.options.forEach((o, j) => lines.push('   ' + String.fromCharCode(65 + j) + '. ' + o));
        lines.push('   答案：' + q.answer + '　（' + q.explanation + '）');
        lines.push('');
      });
      if (ctx.opts.format === 'txt') {
        return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-习题.txt', blob: new Blob([lines.join('\n')], { type: 'text/plain;charset=utf-8' }) }] };
      }
      const blocks = [{ text: '《' + SP.stripExt(ctx.files[0].name) + '》练习题', style: 'h1' }]
        .concat(lines.map(l => ({ text: l, style: 'p', size: 11 })));
      const blob = await SP.Office.blocksToPdf(blocks, { title: '习题' });
      return { files: [{ name: SP.stripExt(ctx.files[0].name) + '-习题.pdf', blob }] };
    },
  });

  /* ---------------- 工具查询 ---------------- */
  T.byId = id => T.tools.find(t => t.id === id);
  T.byCat = cat => T.tools.filter(t => t.cat === cat);

  SP.T = T;
})(window.SP);
