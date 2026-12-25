/* ============================================================
   pdfops.js — PDF 底层操作（基于 pdf-lib 超级分支，支持加密/解密）
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';

  const L = () => window.PDFLib;
  const { PDFDocument, StandardFonts, rgb, degrees, PDFName, PDFNumber, PDFString, PDFArray, PDFDict } = window.PDFLib;

  const Pdf = {};

  /* ---------------- 载入 / 保存 ---------------- */
  Pdf.load = async function (bytes, password) {
    const opts = { updateMetadata: false, capNumbers: true };
    if (password) opts.password = password;
    return PDFDocument.load(bytes, opts);
  };

  Pdf.tryLoad = async function (bytes, password) {
    try {
      return { doc: await Pdf.load(bytes, password), encrypted: false, error: null };
    } catch (e) {
      const msg = String(e && e.message || e);
      const isEnc = /encrypt/i.test(msg) || (e && e.name === 'EncryptedPDFError');
      if (isEnc) return { doc: null, encrypted: true, error: msg };
      // 部分坏文件仍可用 ignoreEncryption 打开
      try {
        const doc = await PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false });
        return { doc, encrypted: false, error: null, recovered: true };
      } catch (e2) {
        return { doc: null, encrypted: false, error: String(e2 && e2.message || e2) };
      }
    }
  };

  Pdf.save = async function (doc, opts) {
    return doc.save(Object.assign({ useObjectStreams: true, addDefaultPage: false }, opts || {}));
  };

  Pdf.newDoc = function () {
    return PDFDocument.create();
  };

  Pdf.pageCount = doc => doc.getPageCount();

  /* ---------------- 合并 / 拆分 / 页面选择 ---------------- */
  Pdf.merge = async function (files, onProgress) {
    const out = await PDFDocument.create();
    for (let i = 0; i < files.length; i++) {
      const bytes = await SP.readArrayBuffer(files[i]);
      const { doc, error } = await Pdf.tryLoad(bytes);
      if (!doc) throw new Error('无法读取 ' + files[i].name + '：' + (error || '未知错误'));
      const pages = await out.copyPages(doc, doc.getPageIndices());
      pages.forEach(p => out.addPage(p));
      if (onProgress) onProgress((i + 1) / files.length);
    }
    out.setProducer('Local PDF Toolbox');
    out.setCreator('Local PDF Toolbox');
    return Pdf.save(out);
  };

  Pdf.selectPages = async function (doc, indices) {
    const out = await PDFDocument.create();
    const pages = await out.copyPages(doc, indices);
    pages.forEach(p => out.addPage(p));
    out.setProducer('Local PDF Toolbox');
    return Pdf.save(out);
  };

  Pdf.splitEvery = async function (doc, n) {
    n = Math.max(1, n | 0);
    const total = doc.getPageCount();
    const results = [];
    for (let start = 0; start < total; start += n) {
      const idx = [];
      for (let i = start; i < Math.min(start + n, total); i++) idx.push(i);
      results.push({ from: start + 1, to: idx[idx.length - 1] + 1, bytes: await Pdf.selectPages(doc, idx) });
    }
    return results;
  };

  Pdf.splitRanges = async function (doc, ranges) {
    const out = [];
    for (const r of ranges) {
      if (!r.indices.length) continue;
      out.push({ from: r.indices[0] + 1, to: r.indices[r.indices.length - 1] + 1, bytes: await Pdf.selectPages(doc, r.indices) });
    }
    return out;
  };

  Pdf.reorder = async function (doc, order) {
    const out = await PDFDocument.create();
    const pages = await out.copyPages(doc, order);
    pages.forEach(p => out.addPage(p));
    return Pdf.save(out);
  };

  /* ---------------- 旋转 ---------------- */
  Pdf.rotate = async function (doc, angle, indices) {
    const list = indices && indices.length ? indices : doc.getPageIndices();
    for (const i of list) {
      if (i < 0 || i >= doc.getPageCount()) continue;
      const page = doc.getPage(i);
      const cur = page.getRotation().angle || 0;
      page.setRotation(degrees(((cur + angle) % 360 + 360) % 360));
    }
    return Pdf.save(doc);
  };

  /* ---------------- 裁剪 ---------------- */
  /** box: {x, y, w, h} 为相对页面（0-1，左上原点）；页面坐标是左下原点 */
  Pdf.crop = async function (doc, boxes) {
    // boxes: 每页一个 {x,y,w,h}（0-1 左上原点），或单对象应用于全部
    const list = Array.isArray(boxes) ? boxes : null;
    const single = Array.isArray(boxes) ? null : boxes;
    doc.getPages().forEach((page, i) => {
      const b = list ? (list[i] || null) : single;
      if (!b) return;
      const { width, height } = page.getSize();
      const mb = page.getMediaBox();
      const x = mb.x + b.x * width;
      const y = mb.y + (1 - b.y - b.h) * height;
      page.setCropBox(x, y, b.w * width, b.h * height);
    });
    return Pdf.save(doc);
  };

  /* ---------------- 扁平化 ---------------- */
  Pdf.flatten = async function (doc) {
    try {
      const form = doc.getForm();
      if (form && form.getFields().length) form.flatten();
    } catch (e) { /* 无表单 */ }
    // 清除注释（链接/批注），让内容彻底固定
    doc.getPages().forEach((page) => {
      const annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray);
      if (annots) page.node.delete(PDFName.of('Annots'));
    });
    return Pdf.save(doc);
  };

  /* ---------------- 文字绘制（支持中文：自动栅格化） ---------------- */
  const PAD = '\u00a0';
  function isLatinOnly(str) {
    return /^[\x20-\x7E\u00A0-\u00FF\n\r\t]*$/.test(str);
  }

  /** 圆角/透明度文字贴图：返回 {ref, width, height, kind:'img'} */
  Pdf.textToImage = async function (doc, text, opts) {
    opts = opts || {};
    const size = opts.size || 24;
    const color = opts.color || '#000000';
    const dpr = 3;
    const canvas = document.createElement('canvas');
    const ctx = canvas.getContext('2d');
    const font = `${size * dpr}px "PingFang SC","Microsoft YaHei","Noto Sans SC","Segoe UI",sans-serif`;
    ctx.font = font;
    const lines = String(text).split('\n');
    const w = Math.max.apply(null, lines.map(l => ctx.measureText(l).width)) + 4 * dpr;
    const lh = size * dpr * 1.28;
    const h = lh * lines.length + 4 * dpr;
    canvas.width = Math.max(2, Math.ceil(w));
    canvas.height = Math.max(2, Math.ceil(h));
    const c2 = canvas.getContext('2d');
    c2.font = font;
    c2.fillStyle = color;
    c2.textBaseline = 'top';
    lines.forEach((l, i) => c2.fillText(l, 2 * dpr, 2 * dpr + i * lh));
    const blob = await SP.canvasToBlob(canvas, 'image/png');
    const bytes = new Uint8Array(await blob.arrayBuffer());
    const img = await doc.embedPng(bytes);
    // 目标尺寸（PDF pt）：canvas 是 dpr 倍
    const wPt = canvas.width / dpr, hPt = canvas.height / dpr;
    return { img, w: wPt, h: hPt, pxW: canvas.width, pxH: canvas.height };
  };

  /**
   * 在页面上绘制一行文字；中文自动转图片。
   * opts: {x,y,size,color,opacity,rotate,align:'left'|'center'|'right', font}
   */
  Pdf.drawTextOnPage = async function (doc, page, text, opts) {
    opts = opts || {};
    const size = opts.size || 16;
    const colorHex = opts.color || '#000000';
    const opacity = opts.opacity == null ? 1 : opts.opacity;
    let x = opts.x || 0, y = opts.y || 0;
    const rot = (opts.rotate || 0) * Math.PI / 180;

    if (isLatinOnly(text)) {
      const font = await doc.embedFont(StandardFonts.Helvetica);
      const c = hexToRgb(colorHex);
      const w = font.widthOfTextAtSize(text, size);
      if (opts.align === 'center') x -= w / 2;
      else if (opts.align === 'right') x -= w;
      page.drawText(text, { x, y, size, font, color: rgb(c[0], c[1], c[2]), opacity, rotate: degrees(opts.rotate || 0) });
      return { width: w, height: size };
    }
    // 中文/其它：栅格化（同一文本按 size/color 缓存，避免平铺时重复嵌入图片）
    const cacheKey = text + '|' + size + '|' + colorHex;
    doc.__textImgCache = doc.__textImgCache || {};
    let cached = doc.__textImgCache[cacheKey];
    if (!cached) {
      cached = await Pdf.textToImage(doc, text, { size, color: colorHex });
      doc.__textImgCache[cacheKey] = cached;
    }
    const { img, w, h } = cached;
    let dx = x, dy = y;
    if (opts.align === 'center') dx -= w / 2;
    else if (opts.align === 'right') dx -= w;
    // drawImage 的 y 是图片下边缘
    page.drawImage(img, {
      x: dx, y: dy - h * 0.22, width: w, height: h, opacity,
      rotate: degrees(opts.rotate || 0),
    });
    return { width: w, height: h };
  };

  function hexToRgb(hex) {
    const m = /^#?([0-9a-f]{6})$/i.exec(String(hex || '#000000'));
    if (!m) return [0, 0, 0];
    const n = parseInt(m[1], 16);
    return [(n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255];
  }
  Pdf.hexToRgb = hexToRgb;

  /* ---------------- 页码 ---------------- */
  const PAGE_POS = {
    'bottom-center': 'bottom-center', 'bottom-right': 'bottom-right', 'bottom-left': 'bottom-left',
    'top-center': 'top-center', 'top-right': 'top-right', 'top-left': 'top-left',
  };

  Pdf.addPageNumbers = async function (doc, opts, onProgress) {
    opts = opts || {};
    const size = opts.size || 11;
    const margin = opts.margin == null ? 28 : opts.margin;
    const startAt = opts.start == null ? 1 : opts.start;
    const pos = PAGE_POS[opts.position] || 'bottom-center';
    const fmt = opts.format || '{n} / {total}';
    const total = doc.getPageCount();
    const only = opts.indices && opts.indices.length ? new Set(opts.indices) : null;
    for (let i = 0; i < total; i++) {
      if (only && !only.has(i)) continue;
      const page = doc.getPage(i);
      const { width, height } = page.getSize();
      const n = startAt + i;
      const label = fmt.replace(/\{n\}/g, n).replace(/\{total\}/g, total);
      const isTop = pos.startsWith('top');
      const y = isTop ? height - margin - size * 0.9 : margin;
      let x;
      if (pos.endsWith('right')) x = width - margin;
      else if (pos.endsWith('left')) x = margin;
      else x = width / 2;
      if (pos.endsWith('right')) {
        await Pdf.drawTextOnPage(doc, page, label, { x, y, size, color: opts.color || '#333333', opacity: opts.opacity == null ? 1 : opts.opacity, align: 'right' });
      } else if (pos.endsWith('left')) {
        await Pdf.drawTextOnPage(doc, page, label, { x, y, size, color: opts.color || '#333333', opacity: opts.opacity == null ? 1 : opts.opacity, align: 'left' });
      } else {
        await Pdf.drawTextOnPage(doc, page, label, { x, y, size, color: opts.color || '#333333', opacity: opts.opacity == null ? 1 : opts.opacity, align: 'center' });
      }
      if (onProgress && (i % 5 === 0 || i === total - 1)) onProgress((i + 1) / total);
    }
    return Pdf.save(doc);
  };

  /* ---------------- 水印 ---------------- */
  Pdf.watermark = async function (doc, opts, onProgress) {
    opts = opts || {};
    const text = opts.text || 'CONFIDENTIAL';
    const size = opts.size || 0; // 0 = 自适应
    const opacity = opts.opacity == null ? 0.16 : opts.opacity;
    const rotate = opts.rotate == null ? -30 : opts.rotate;
    const tile = !!opts.tile;
    const total = doc.getPageCount();
    for (let i = 0; i < total; i++) {
      const page = doc.getPage(i);
      const { width, height } = page.getSize();
      const fs = size || Math.max(18, Math.min(width, height) / Math.max(6, text.length * 0.42));
      if (tile) {
        const stepX = Math.max(120, fs * Math.max(4, text.length * 0.58));
        const stepY = Math.max(90, fs * 4);
        for (let y = -height * 0.2; y < height * 1.2; y += stepY) {
          for (let x = -width * 0.2; x < width * 1.2; x += stepX) {
            await Pdf.drawTextOnPage(doc, page, text, {
              x: x + (Math.round(y / stepY) % 2 ? stepX / 2 : 0), y,
              size: fs, color: opts.color || '#ff3b30', opacity, rotate,
            });
          }
        }
      } else {
        const pos = opts.position || 'center';
        let x = width / 2, y = height / 2;
        if (pos === 'top') y = height - height / 4;
        if (pos === 'bottom') y = height / 4;
        await Pdf.drawTextOnPage(doc, page, text, {
          x, y, size: fs, color: opts.color || '#ff3b30', opacity, rotate, align: 'center',
        });
      }
      if (onProgress && (i % 3 === 0 || i === total - 1)) onProgress((i + 1) / total);
    }
    return Pdf.save(doc);
  };

  /* ---------------- 元数据 / PDF-A ---------------- */
  Pdf.setMetadata = async function (doc, meta) {
    if (meta.title) doc.setTitle(meta.title);
    if (meta.author) doc.setAuthor(meta.author);
    if (meta.subject) doc.setSubject(meta.subject);
    if (meta.keywords) doc.setKeywords(String(meta.keywords).split(/[,，;；]/).map(s => s.trim()).filter(Boolean));
    if (meta.creator) doc.setCreator(meta.creator);
    if (meta.producer) doc.setProducer(meta.producer);
    if (meta.language) doc.setLanguage(meta.language);
    return Pdf.save(doc);
  };

  Pdf.toPdfA = async function (doc, meta) {
    meta = meta || {};
    const now = new Date().toISOString();
    const title = meta.title || 'Document';
    const xmp = `<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">
   <dc:title><rdf:Alt><rdf:li xml:lang="x-default">${SP.escapeHtml(title)}</rdf:li></rdf:Alt></dc:title>
   <dc:creator><rdf:Seq><rdf:li>${SP.escapeHtml(meta.author || 'Unknown')}</rdf:li></rdf:Seq></dc:creator>
  </rdf:Description>
  <rdf:Description rdf:about="" xmlns:xmp="http://ns.adobe.com/xap/1.0/">
   <xmp:CreatorTool>${SP.escapeHtml(meta.creator || 'Local PDF Toolbox')}</xmp:CreatorTool>
   <xmp:CreateDate>${now}</xmp:CreateDate>
   <xmp:ModifyDate>${now}</xmp:ModifyDate>
  </rdf:Description>
  <rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">
   <pdfaid:part>1</pdfaid:part>
   <pdfaid:conformance>B</pdfaid:conformance>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>`;
    const ctx = doc.context;
    const stream = ctx.stream(xmp, { Type: 'Metadata', Subtype: 'XML' });
    const ref = ctx.register(stream);
    doc.catalog.set(PDFName.of('Metadata'), ref);
    doc.catalog.set(PDFName.of('Lang'), PDFString.of(meta.language || 'zh-CN'));
    doc.catalog.set(PDFName.of('Version'), PDFName.of('1.4'));
    await Pdf.setMetadata(doc, {
      title, author: meta.author || 'Unknown', subject: meta.subject || '',
      keywords: meta.keywords || '', creator: meta.creator || 'Local PDF Toolbox',
      producer: 'Local PDF Toolbox (PDF/A-1b mode)',
    });
    return Pdf.save(doc);
  };

  /* ---------------- 加密 / 解密 ---------------- */
  Pdf.protect = async function (doc, opts) {
    opts = opts || {};
    if (!opts.userPassword && !opts.ownerPassword) throw new Error('请至少设置一个打开密码');
    const perms = opts.permissions || {};
    const perm = {
      printing: perms.printing === false ? false : (perms.printing === 'low' ? 'lowResolution' : 'highResolution'),
      modifying: perms.modifying !== false,
      copying: perms.copying !== false,
      annotating: perms.annotating !== false,
      fillingForms: perms.fillingForms !== false,
      contentAccessibility: perms.contentAccessibility !== false,
      documentAssembly: perms.documentAssembly !== false,
    };
    // 注意：加密是独立 API（doc.encrypt），不是 save() 的选项
    doc.encrypt({
      userPassword: opts.userPassword || undefined,
      ownerPassword: opts.ownerPassword || opts.userPassword,
      permissions: perm,
    });
    return Pdf.save(doc);
  };

  Pdf.unlock = async function (bytes, password) {
    const attempts = [];
    if (password) attempts.push({ password });
    attempts.push({ password: '' });      // 只有权限密码（owner password）时，空用户密码可解
    attempts.push({ updateMetadata: false });
    let src = null, lastErr = null;
    for (const opt of attempts) {
      try { src = await PDFDocument.load(bytes, opt); break; }
      catch (e) { lastErr = e; }
    }
    if (!src) {
      const msg = String(lastErr && lastErr.message || lastErr);
      if (/encrypt|password/i.test(msg) || (lastErr && lastErr.name === 'EncryptedPDFError')) {
        throw new Error('这个 PDF 设置了打开密码，请在上方填写当前密码后再解锁');
      }
      throw new Error('无法打开 PDF：' + msg);
    }
    // 先尝试直接清掉加密字典再保存
    try {
      const ctx = src.context;
      if (ctx.trailerInfo && ctx.trailerInfo.Encrypt) delete ctx.trailerInfo.Encrypt;
      const direct = await Pdf.save(src);
      if (!/\/Encrypt/.test(new TextDecoder('latin1').decode(direct.slice(0, Math.min(direct.length, 20000))))) {
        return direct;
      }
    } catch (e) { /* 回退重建 */ }
    // 回退：把已解密的页面复制进全新文档（彻底移除加密结构）
    const out = await PDFDocument.create();
    const pages = await out.copyPages(src, src.getPageIndices());
    pages.forEach(p => out.addPage(p));
    try {
      out.setTitle(src.getTitle() || '');
      out.setAuthor(src.getAuthor() || '');
      out.setSubject(src.getSubject() || '');
      out.setProducer('Local PDF Toolbox');
      out.setCreator(src.getCreator() || 'Local PDF Toolbox');
    } catch (e) { /* 元数据忽略 */ }
    return Pdf.save(out);
  };

  /* ---------------- 图片 -> PDF ---------------- */
  Pdf.imagesToPdf = async function (files, opts, onProgress) {
    opts = opts || {};
    const doc = await PDFDocument.create();
    const pageSize = opts.pageSize || 'fit';
    const margin = opts.margin || 0;
    let i = 0;
    for (const file of files) {
      const { bytes, kind } = await SP.imageBytesForPdfLib(file);
      const img = kind === 'jpg' ? await doc.embedJpg(bytes) : await doc.embedPng(bytes);
      if (pageSize === 'a4') {
        const portrait = opts.orientation === 'portrait' || (opts.orientation !== 'landscape' && img.height >= img.width);
        const W = portrait ? 595.28 : 841.89;
        const H = portrait ? 841.89 : 595.28;
        const page = doc.addPage([W, H]);
        const availW = W - margin * 2, availH = H - margin * 2;
        const scale = Math.min(availW / img.width, availH / img.height, 1e9);
        const w = img.width * scale, h = img.height * scale;
        page.drawImage(img, { x: (W - w) / 2, y: (H - h) / 2, width: w, height: h });
      } else {
        const page = doc.addPage([img.width + margin * 2, img.height + margin * 2]);
        page.drawImage(img, { x: margin, y: margin, width: img.width, height: img.height });
      }
      i++;
      if (onProgress) onProgress(i / files.length);
    }
    doc.setProducer('Local PDF Toolbox');
    return Pdf.save(doc);
  };

  /* ---------------- PDF -> 图片 ---------------- */
  Pdf.pdfToImages = async function (bytes, opts, onProgress) {
    const pdfDoc = await SP.openPdf(bytes, opts.password);
    const out = [];
    const scale = opts.scale || 2;
    const type = opts.type === 'jpeg' ? 'image/jpeg' : 'image/png';
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const { canvas } = await SP.renderPdfPage(pdfDoc, i, { scale });
      const blob = await SP.canvasToBlob(canvas, type, opts.quality == null ? 0.92 : opts.quality);
      out.push({ page: i, blob });
      if (onProgress) onProgress(i / pdfDoc.numPages);
    }
    pdfDoc.destroy && pdfDoc.destroy();
    return out;
  };

  /* ---------------- 页面栅格化（用于压缩 / OCR / 扁平化重绘） ---------------- */
  Pdf.rasterize = async function (bytes, opts, onProgress) {
    opts = opts || {};
    const pdfDoc = await SP.openPdf(bytes, opts.password);
    const scale = opts.scale || 1.6;
    const quality = opts.quality == null ? 0.72 : opts.quality;
    const out = await PDFDocument.create();
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const { canvas } = await SP.renderPdfPage(pdfDoc, i, { scale });
      const blob = await SP.canvasToBlob(canvas, 'image/jpeg', quality);
      const jpg = await out.embedJpg(new Uint8Array(await blob.arrayBuffer()));
      const page = out.addPage([canvas.width / scale, canvas.height / scale]);
      page.drawImage(jpg, { x: 0, y: 0, width: canvas.width / scale, height: canvas.height / scale });
      if (onProgress) onProgress(i / pdfDoc.numPages);
    }
    pdfDoc.destroy && pdfDoc.destroy();
    out.setProducer('Local PDF Toolbox');
    return Pdf.save(out);
  };

  /* ---------------- 表单 ---------------- */
  Pdf.formFields = function (doc) {
    try {
      const form = doc.getForm();
      return form.getFields().map(f => {
        let type = '其它';
        if (typeof f.setText === 'function') type = '文本';
        else if (typeof f.check === 'function') type = '复选框';
        else if (typeof f.select === 'function') type = '下拉/列表';
        else if (typeof f.addImage === 'function') type = '签名';
        let value = '';
        try {
          if (type === '文本') value = f.getText() || '';
          else if (type === '复选框') value = f.isChecked() ? 'true' : 'false';
          else if (type === '下拉/列表') value = (f.getSelected() || [])[0] || '';
        } catch (e) { /* 单个字段读取失败忽略 */ }
        return { name: f.getName(), type, value, field: f };
      });
    } catch (e) { return []; }
  };

  Pdf.fillForm = async function (doc, values) {
    const form = doc.getForm();
    for (const [name, raw] of Object.entries(values || {})) {
      const val = String(raw == null ? '' : raw);
      try {
        const f = form.getField(name);
        if (!f) continue;
        if (typeof f.setText === 'function') {
          f.setText(val);
        } else if (typeof f.check === 'function' || typeof f.uncheck === 'function') {
          if (/^(true|on|yes|1|是|✓|x)$/i.test(val.trim())) { typeof f.check === 'function' && f.check(); }
          else if (/^(false|off|no|0|否)$/i.test(val.trim())) { typeof f.uncheck === 'function' && f.uncheck(); }
        } else if (typeof f.select === 'function') {
          f.select(val);
        }
      } catch (e) { /* 忽略单个字段错误 */ }
    }
    try { form.updateFieldAppearances(); } catch (e) { }
    return Pdf.save(doc);
  };

  SP.Pdf = Pdf;
})(window.SP);
