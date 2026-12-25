/* ============================================================
   core.js — 基础设施：DOM 助手、文件 IO、下载、Toast、PDF.js 绑定
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';

  /* ---------------- DOM ---------------- */
  SP.$ = (sel, root) => (root || document).querySelector(sel);
  SP.$$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));

  SP.el = function (tag, attrs, children) {
    const node = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (v == null || v === false) continue;
        if (k === 'class') node.className = v;
        else if (k === 'html') node.innerHTML = v;
        else if (k === 'text') node.textContent = v;
        else if (k === 'style' && typeof v === 'object') Object.assign(node.style, v);
        else if (k.startsWith('on') && typeof v === 'function') node.addEventListener(k.slice(2).toLowerCase(), v);
        else if (v === true) node.setAttribute(k, '');
        else node.setAttribute(k, v);
      }
    }
    if (children != null) {
      (Array.isArray(children) ? children : [children]).forEach(c => {
        if (c == null || c === false) return;
        node.appendChild(typeof c === 'string' || typeof c === 'number' ? document.createTextNode(String(c)) : c);
      });
    }
    return node;
  };

  SP.escapeHtml = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* ---------------- 格式化 ---------------- */
  SP.fmtSize = function (bytes) {
    if (bytes == null || isNaN(bytes)) return '—';
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / 1024 / 1024).toFixed(2) + ' MB';
  };

  SP.stripExt = n => n.replace(/\.[^.]+$/, '');
  SP.extOf = n => (n.match(/\.([^.]+)$/) || [, ''])[1].toLowerCase();
  SP.baseName = n => (n.split(/[\\/]/).pop() || n);

  /* ---------------- Toast ---------------- */
  SP.toast = function (msg, type) {
    const box = document.getElementById('toasts');
    if (!box) { console.log(msg); return; }
    const t = document.createElement('div');
    t.className = 'toast' + (type ? ' ' + type : '');
    t.textContent = msg;
    box.appendChild(t);
    setTimeout(() => { t.style.opacity = '0'; t.style.transform = 'translateY(6px)'; t.style.transition = '.25s'; }, 3200);
    setTimeout(() => t.remove(), 3600);
  };

  SP.sleep = ms => new Promise(r => setTimeout(r, ms));
  SP.nextFrame = () => new Promise(r => requestAnimationFrame(() => r()));

  /* ---------------- 文件读取 ---------------- */
  SP.readArrayBuffer = file => new Promise((res, rej) => {
    const fr = new FileReader();
    fr.onload = () => res(fr.result);
    fr.onerror = () => rej(fr.error || new Error('读取文件失败'));
    fr.readAsArrayBuffer(file);
  });

  SP.readDataURL = file => new Promise((res, rej) => {
    const fr = new FileReader();
    fr.onload = () => res(fr.result);
    fr.onerror = () => rej(fr.error || new Error('读取文件失败'));
    fr.readAsDataURL(file);
  });

  SP.readText = file => new Promise((res, rej) => {
    const fr = new FileReader();
    fr.onload = () => res(fr.result);
    fr.onerror = () => rej(fr.error || new Error('读取文件失败'));
    fr.readAsText(file);
  });

  SP.blobOf = (bytes, type) => new Blob([bytes], { type: type || 'application/octet-stream' });

  /* ---------------- 下载 ---------------- */
  SP.download = function (blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 9000);
  };

  /** files: [{name, blob}] -> 逐个下载；多于 1 个时同时提供 zip */
  SP.downloadAll = async function (files, zipName) {
    if (!files || !files.length) return;
    if (files.length === 1) { SP.download(files[0].blob, files[0].name); return; }
    const zip = new JSZip();
    const used = new Set();
    for (const f of files) {
      let name = f.name, i = 2;
      while (used.has(name)) { name = SP.stripExt(f.name) + ' (' + i++ + ')' + (f.name.match(/\.[^.]+$/) || [''])[0]; }
      used.add(name);
      zip.file(name, f.blob);
    }
    const out = await zip.generateAsync({ type: 'blob' });
    SP.download(out, zipName || 'localpdf-output.zip');
  };

  SP.zipFiles = async function (files, zipName) {
    const zip = new JSZip();
    files.forEach(f => zip.file(f.name, f.blob));
    return zip.generateAsync({ type: 'blob' });
  };

  /* ---------------- Canvas / 图片 ---------------- */
  SP.canvasToBlob = (canvas, type, quality) => new Promise(res =>
    canvas.toBlob(b => res(b), type || 'image/png', quality == null ? 0.92 : quality)
  );

  SP.loadImageEl = function (src) {
    return new Promise((res, rej) => {
      const img = new Image();
      img.onload = () => res(img);
      img.onerror = () => rej(new Error('图片解码失败'));
      img.src = src;
    });
  };

  SP.loadImageFile = async file => SP.loadImageEl(await SP.readDataURL(file));

  /** 把图片转成 pdf-lib 可嵌入的 PNG/JPEG 字节（必要时先用 canvas 转码） */
  SP.imageBytesForPdfLib = async function (file) {
    const type = file.type || '';
    const name = (file.name || '').toLowerCase();
    const isJpg = /jpe?g$/.test(name) || type === 'image/jpeg';
    const isPng = /\.png$/.test(name) || type === 'image/png';
    if (isJpg || isPng) {
      return { bytes: new Uint8Array(await SP.readArrayBuffer(file)), kind: isJpg ? 'jpg' : 'png' };
    }
    // 其它（webp/gif/bmp/tiff/heic 等）交给浏览器解码，再编码为 PNG
    const img = await SP.loadImageFile(file);
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext('2d');
    ctx.drawImage(img, 0, 0);
    const blob = await SP.canvasToBlob(canvas, 'image/png');
    return { bytes: new Uint8Array(await blob.arrayBuffer()), kind: 'png' };
  };

  /* ---------------- PDF.js ---------------- */
  SP.pdfjsReady = false;
  SP.initPdfjs = function () {
    if (SP.pdfjsReady) return;
    if (!window.pdfjsLib) throw new Error('PDF.js 未加载');
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
    SP.pdfjsReady = true;
  };

  SP.openPdf = async function (data, password) {
    SP.initPdfjs();
    const source = data instanceof Uint8Array ? data : new Uint8Array(data);
    // pdf.js 会把 data 的底层 ArrayBuffer transfer 给 worker，必须传副本，
    // 否则调用方拿到的 buffer 会被 detach（后续再读就是空的）。
    const bytes = source.slice();
    const params = { data: bytes, disableAutoFetch: false, isEvalSupported: false };
    if (password) params.password = password;
    return window.pdfjsLib.getDocument(params).promise;
  };

  /** 渲染一页到 canvas。返回 {canvas, width, height, viewport} */
  SP.renderPdfPage = async function (pdfDoc, pageNum, opts) {
    opts = opts || {};
    const page = await pdfDoc.getPage(pageNum);
    const scale = opts.scale || 1.5;
    const vp = page.getViewport({ scale, rotation: opts.rotation || 0 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(vp.width);
    canvas.height = Math.ceil(vp.height);
    const ctx = canvas.getContext('2d', { alpha: false });
    if (!opts.transparent) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height); }
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return { canvas, width: canvas.width, height: canvas.height, viewport: vp, page };
  };

  /** 抽取全文：返回 [{page:1, text:'...'}...] */
  SP.extractPdfText = async function (pdfDoc, onProgress) {
    const out = [];
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const page = await pdfDoc.getPage(i);
      const tc = await page.getTextContent();
      let last = null, parts = [];
      for (const it of tc.items) {
        if (last && it.transform && last.transform && Math.abs(it.transform[5] - last.transform[5]) > 2) parts.push('\n');
        parts.push(it.str);
        if (it.hasEOL) parts.push('\n');
        last = it;
      }
      out.push({ page: i, text: parts.join('').replace(/[ \t]+\n/g, '\n') });
      if (onProgress) onProgress(i / pdfDoc.numPages);
    }
    return out;
  };

  /** 保留版面行：按 y 坐标聚合成行，带 x 起点与字号，便于生成 docx / xlsx */
  SP.extractPdfLines = async function (pdfDoc, onProgress) {
    const pages = [];
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const page = await pdfDoc.getPage(i);
      const tc = await page.getTextContent();
      const rows = new Map();
      for (const it of tc.items) {
        if (!it.str || !it.str.trim()) continue;
        const y = Math.round(it.transform[5] / 3) * 3;
        if (!rows.has(y)) rows.set(y, []);
        // transform[0] 约等于字号（水平缩放）
        rows.get(y).push({ x: it.transform[4], s: it.str, size: Math.abs(it.transform[0]) || it.height || 10 });
      }
      const ys = Array.from(rows.keys()).sort((a, b) => b - a);
      const lineObjs = ys.map(y => {
        const items = rows.get(y).sort((a, b) => a.x - b.x);
        let s = '', prevX = null, prevEnd = 0;
        let maxSize = 0;
        for (const it of items) {
          if (prevX != null && it.x - prevEnd > 12) s += '   ';
          else if (prevX != null && it.x - prevEnd > 2) s += ' ';
          s += it.s;
          prevX = it.x;
          prevEnd = it.x + it.s.length * (it.size * 0.52);
          if (it.size > maxSize) maxSize = it.size;
        }
        return {
          text: s.replace(/\s+$/g, ''),
          x: items.length ? items[0].x : 0,
          size: maxSize || 10,
        };
      }).filter(l => l.text.trim().length);
      pages.push({ page: i, lines: lineObjs.map(l => l.text), rows: lineObjs });
      if (onProgress) onProgress(i / pdfDoc.numPages);
    }
    return pages;
  };

  /* ---------------- 页范围解析 ---------------- */
  /** "1-3,5,8-9" + total -> 0-based 索引数组（去重保序） */
  SP.parseRanges = function (str, total) {
    const clean = String(str || '').replace(/，/g, ',').replace(/\s+/g, '');
    if (!clean) return null;
    const set = [];
    const seen = new Set();
    for (const part of clean.split(',')) {
      if (!part) continue;
      const m = part.match(/^(\d+)(?:-(\d+))?$/);
      if (!m) continue;
      let a = parseInt(m[1], 10), b = m[2] ? parseInt(m[2], 10) : a;
      if (a > b) [a, b] = [b, a];
      for (let i = a; i <= b; i++) {
        const idx = i - 1;
        if (idx >= 0 && idx < total && !seen.has(idx)) { seen.add(idx); set.push(idx); }
      }
    }
    return set;
  };

  SP.rangesToText = function (indices) {
    // [0,1,2,5] -> "1-3,6"
    const arr = Array.from(new Set(indices)).sort((a, b) => a - b);
    if (!arr.length) return '';
    const out = [];
    let start = arr[0], prev = arr[0];
    for (let i = 1; i < arr.length; i++) {
      if (arr[i] === prev + 1) { prev = arr[i]; continue; }
      out.push(start === prev ? String(start + 1) : (start + 1) + '-' + (prev + 1));
      start = prev = arr[i];
    }
    out.push(start === prev ? String(start + 1) : (start + 1) + '-' + (prev + 1));
    return out.join(',');
  };

  /* ---------------- 文件选择 ---------------- */
  SP.pickFiles = function (accept, multiple) {
    return new Promise(res => {
      const inp = document.createElement('input');
      inp.type = 'file';
      inp.accept = accept || '';
      inp.multiple = multiple !== false;
      inp.onchange = () => res(Array.from(inp.files || []));
      inp.click();
    });
  };

  SP.acceptOf = function (tool) {
    const exts = tool.accept;
    if (!exts) return '';
    if (Array.isArray(exts)) return exts.map(e => e.startsWith('.') ? e : '.' + e).join(',');
    return exts;
  };

  /* ---------------- 杂项 ---------------- */
  SP.debounce = function (fn, ms) {
    let t;
    return function () { clearTimeout(t); const a = arguments, s = this; t = setTimeout(() => fn.apply(s, a), ms || 200); };
  };

  SP.uid = () => 'id' + Math.random().toString(36).slice(2, 9);

  SP.today = () => {
    const d = new Date();
    const p = n => String(n).padStart(2, '0');
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  };

})(window.SP);
