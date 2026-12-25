/* ============================================================
   docxrender.js — Word(.docx) 高保真转 PDF
   思路：用 docx-preview 按 OOXML 还原真实版式（页面尺寸/页边距/字体/
   字号/行距/表格/合并单元格/图片/页眉页脚），再按打印页高做物理分页，
   最后逐页高分辨率渲染进 PDF。
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';

  const DocxRender = {};
  const PX2PT = 72 / 96;      // CSS px -> PDF pt
  const TWIP2PX = 96 / 1440;  // twips -> CSS px

  /* ---------- 从 docx 的 sectPr 读页面尺寸与页边距 ---------- */
  async function readPageSetup(arrayBuffer) {
    const fallback = {
      wPx: 794, hPx: 1123,
      pad: { top: 96, right: 120, bottom: 96, left: 120 },
    };
    try {
      const zip = await JSZip.loadAsync(arrayBuffer);
      const xml = await zip.file('word/document.xml').async('string');
      const m = xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/);
      if (!m) return fallback;
      const sect = m[0];
      const pg = sect.match(/<w:pgSz([^/]*)\/>/);
      const mar = sect.match(/<w:pgMar([^/]*)\/>/);
      const attr = (str, name) => {
        const r = new RegExp(name + '="(-?\\d+)"').exec(str || '');
        return r ? parseInt(r[1], 10) : null;
      };
      let wTw = pg ? attr(pg[1], 'w') : null;
      let hTw = pg ? attr(pg[1], 'h') : null;
      if (!wTw || !hTw) return fallback;
      const landscape = pg && /w:orient="landscape"/.test(pg[1]);
      if (landscape && wTw < hTw) { const t = wTw; wTw = hTw; hTw = t; }
      const pad = {
        top: (mar ? attr(mar[1], 'top') : 1440) * TWIP2PX,
        right: (mar ? attr(mar[1], 'right') : 1800) * TWIP2PX,
        bottom: (mar ? attr(mar[1], 'bottom') : 1440) * TWIP2PX,
        left: (mar ? attr(mar[1], 'left') : 1800) * TWIP2PX,
      };
      return { wPx: wTw * TWIP2PX, hPx: hTw * TWIP2PX, pad };
    } catch (e) {
      return fallback;
    }
  }

  /* ---------- 隐藏渲染宿主 ---------- */
  function makeHost(widthPx) {
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-20000px;top:0;background:#fff;z-index:-1;' +
      'width:' + Math.ceil(widthPx) + 'px;pointer-events:none;';
    document.body.appendChild(host);
    return host;
  }

  /* ---------- 分页 ---------- */
  function newPage(widthPx, heightPx, pad, baseClass) {
    const sec = document.createElement('section');
    sec.className = (baseClass || 'docx') + ' sp-page';
    sec.style.cssText = [
      'box-sizing:border-box',
      'width:' + widthPx + 'px',
      'height:' + heightPx + 'px',
      'padding:' + pad.top + 'px ' + pad.right + 'px ' + pad.bottom + 'px ' + pad.left + 'px',
      'background:#fff',
      'overflow:hidden',
      'position:relative',
      'margin:0',
    ].join(';');
    return sec;
  }

  function marginBottomOf(el) {
    const mb = parseFloat(getComputedStyle(el).marginBottom) || 0;
    return mb;
  }

  function cloneTableShell(table) {
    const t = document.createElement('table');
    for (const a of Array.from(table.attributes)) t.setAttribute(a.name, a.value);
    t.style.width = table.getBoundingClientRect().width + 'px';
    const colgroup = table.querySelector('colgroup');
    if (colgroup) t.appendChild(colgroup.cloneNode(true));
    const thead = table.querySelector('thead');
    if (thead) t.appendChild(thead.cloneNode(true));
    return t;
  }

  /**
   * 把流式内容按页高切分。返回 section[]（每页一个）
   * opts.repeatHeader: 表格跨页时是否重复表头行
   */
  function paginate(sourceSection, pageW, pageH, pad, opts, mount) {
    opts = opts || {};
    const contentH = pageH - pad.top - pad.bottom;
    const pages = [];
    let cur = newPage(pageW, pageH, pad, 'docx');
    pages.push(cur);
    if (mount) mount.appendChild(cur);   // 必须在文档流里才会有真实布局高度
    let y = 0;

    const startNewPage = () => {
      cur = newPage(pageW, pageH, pad, 'docx');
      pages.push(cur);
      if (mount) mount.appendChild(cur);
      y = 0;
    };

    // 收集顶层块（跳过表格/段落内部的嵌套元素，避免重复或错位）
    const blockSel = 'table,p,h1,h2,h3,h4,h5,h6,img,ul,ol,pre,blockquote,figure';
    const blocks = [];
    sourceSection.querySelectorAll(blockSel).forEach(el => {
      if (el.tagName !== 'TABLE' && el.closest('table')) return;      // 表格内部的 p 由表格整体处理
      const anc = el.parentElement && el.parentElement.closest('table,p,li,ul,ol,blockquote');
      if (anc) return;                                                // 嵌套块交给外层
      blocks.push(el);
    });
    if (!blocks.length) blocks.push(...Array.from(sourceSection.children));
    const children = blocks;
    // 测量源节点高度：源 section 已按真实宽度渲染
    const measure = el => {
      const r = el.getBoundingClientRect();
      return r.height + marginBottomOf(el);
    };

    for (const node of children) {
      if (node.nodeType === 3) {
        const sp = document.createElement('span');
        sp.textContent = node.textContent;
        cur.appendChild(sp);
        y += 20;
        continue;
      }
      if (node.tagName === 'TABLE') {
        const rows = Array.from(node.rows);
        if (!rows.length) continue;
        const rowH = rows.map(r => Math.max(1, r.getBoundingClientRect().height));
        const headerCount = opts.repeatHeader ? Math.min(2, rows.length) : 0;
        const headerH = rowH.slice(0, headerCount).reduce((a, b) => a + b, 0);

        // 1) 先算出每一页放哪些行（用原始表格的真实行高）
        const ranges = [];
        let i = 0, start = 0, acc = 0;
        let avail = Math.max(40, contentH - y);
        while (i < rows.length) {
          const need = rowH[i] + (start === 0 ? 0 : 0);
          if (i > start && acc + need > avail) {
            ranges.push([start, i]);
            start = i; acc = 0;
            avail = contentH - headerH;
          }
          acc += need;
          i++;
        }
        if (start < rows.length) ranges.push([start, rows.length]);

        // 2) 每页用一个“整表克隆”，只删掉不属于本页的行 —— 列宽/边框/合并样式全保留
        ranges.forEach((range, ri) => {
          if (ri > 0) startNewPage();
          const clone = node.cloneNode(true);
          const cloneRows = Array.from(clone.rows);
          const keep = new Set();
          for (let k = range[0]; k < range[1]; k++) keep.add(k);
          if (ri > 0 && headerCount) for (let k = 0; k < headerCount; k++) keep.add(k);
          // 从后往前删，避免索引错位
          for (let k = cloneRows.length - 1; k >= 0; k--) {
            if (!keep.has(k)) cloneRows[k].remove();
          }
          clone.style.width = node.getBoundingClientRect().width + 'px';
          cur.appendChild(clone);
        });
        y = Array.from(cur.children).reduce((a, el) => a + el.getBoundingClientRect().height, 0);
        y = Math.min(contentH, y);
        continue;
      }
      const h = measure(node);
      if (h > contentH) { // 超高的段落/图片：单独一页
        if (y > 0) startNewPage();
        cur.appendChild(node.cloneNode(true));
        y = contentH;
        startNewPage();
        continue;
      }
      // 空段落不触发换页（否则会多出整页空白）
      if (y + h > contentH && y > 0 && h > 6) startNewPage();
      cur.appendChild(node.cloneNode(true));
      y += h;
    }
    // 去掉尾部的纯空白页（空段落常驻在文档末尾）
    while (pages.length > 1) {
      const last = pages[pages.length - 1];
      const txt = (last.textContent || '').replace(/\s+/g, '');
      const hasMedia = last.querySelector('img,table,svg,canvas');
      if (!txt && !hasMedia) { last.remove(); pages.pop(); } else break;
    }
    return pages;
  }

  /* ---------- 文本层（拉丁字符，可搜索） ---------- */
  async function drawTextLayer(pdf, pageEl, pageWpx, pageHpx, box) {
    const shapes = [];
    const walker = document.createTreeWalker(pageEl, NodeFilter.SHOW_TEXT, null);
    let n;
    while ((n = walker.nextNode())) {
      const text = n.textContent.replace(/\s+/g, ' ').trim();
      if (!text) continue;
      const range = document.createRange();
      range.selectNodeContents(n);
      const rects = Array.from(range.getClientRects());
      for (const r of rects) {
        const latin = (text.match(/[\x20-\x7E]/g) || []).join('').trim();
        if (!latin) continue;
        shapes.push({
          x: (r.left - box.left) * 1,
          y: (r.top - box.top) * 1,
          w: r.width,
          h: r.height,
          text: latin,
        });
      }
    }
    for (const s of shapes) {
      const xpt = s.x * PX2PT;
      const ypt = (pageHpx - s.y - s.h) * PX2PT;
      const size = Math.max(3, s.h * 0.78 * PX2PT);
      try {
        pdf.setFontSize(size);
        pdf.setTextColor(255, 255, 255);
        pdf.text(s.text, xpt, pageHpx * PX2PT - ypt, { renderingMode: 'invisible' });
      } catch (e) { /* 文本层失败不影响画面 */ }
    }
  }

  /* ---------- 主入口 ---------- */
  /**
   * toPdf(arrayBuffer, opts) -> { blob, pages, ms }
   * opts: { scale:2, repeatHeader:true, textLayer:false, onProgress }
   */
  DocxRender.toPdf = async function (arrayBuffer, opts) {
    opts = opts || {};
    if (!window.docx) throw new Error('docx-preview 未加载');
    const scale = opts.scale || 2;
    const setup = await readPageSetup(arrayBuffer);
    const pageW = setup.wPx, pageH = setup.hPx, pad = setup.pad;

    const host = makeHost(pageW);
    try {
      await document.fonts.ready;
      await window.docx.renderAsync(arrayBuffer, host, null, {
        className: 'docx',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: false,
        ignoreLastRenderedPageBreak: true,
        experimental: true,
        useBase64URL: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
      });
      const source = host.querySelector('section.docx');
      if (!source) throw new Error('docx 渲染失败：无法解析文档结构');

      // 让源 section 以真实页面宽度排版
      source.style.width = pageW + 'px';
      source.style.boxSizing = 'border-box';
      source.style.padding = pad.top + 'px ' + pad.right + 'px ' + pad.bottom + 'px ' + pad.left + 'px';
      source.style.height = 'auto';
      source.style.minHeight = '0';
      await new Promise(r => requestAnimationFrame(() => r()));

      // 分页结果挂到宿主里（必须在文档流中，否则测不到行高）
      const wrap = document.createElement('div');
      wrap.className = 'docx-wrapper';
      wrap.style.cssText = 'padding:0;background:#fff;position:relative';
      host.appendChild(wrap);
      const pages = paginate(source, pageW, pageH, pad, { repeatHeader: !!opts.repeatHeader }, wrap);
      source.remove();
      await new Promise(r => requestAnimationFrame(() => r()));
      await document.fonts.ready;

      const { jsPDF } = window.jspdf;
      const pdf = new jsPDF({
        unit: 'pt',
        format: [pageW * PX2PT, pageH * PX2PT],
        orientation: pageW > pageH ? 'landscape' : 'portrait',
        compress: true,
      });
      pdf.setProperties({ creator: 'Local PDF Toolbox', title: opts.title || 'document' });

      for (let i = 0; i < pages.length; i++) {
        if (opts.onProgress) opts.onProgress((i) / pages.length, '渲染第 ' + (i + 1) + '/' + pages.length + ' 页');
        if (i) pdf.addPage([pageW * PX2PT, pageH * PX2PT], pageW > pageH ? 'landscape' : 'portrait');
        const canvas = await window.html2canvas(pages[i], {
          scale,
          backgroundColor: '#ffffff',
          useCORS: true,
          logging: false,
          width: pageW,
          height: pageH,
          windowWidth: pageW,
          windowHeight: pageH,
          scrollX: 0,
          scrollY: 0,
          removeContainer: true,
        });
        const data = canvas.toDataURL('image/jpeg', 0.94);
        pdf.addImage(data, 'JPEG', 0, 0, pageW * PX2PT, pageH * PX2PT, undefined, 'FAST');
        if (opts.textLayer) {
          try { await drawTextLayer(pdf, pages[i], pageW, pageH, pages[i].getBoundingClientRect()); } catch (e) { }
        }
        canvas.width = canvas.height = 0;
      }
      if (opts.onProgress) opts.onProgress(1, '完成');
      const blob = pdf.output('blob');
      const debug = pages.map((p, i) => ({
        page: i + 1,
        rows: p.querySelectorAll('tr').length,
        chars: (p.textContent || '').replace(/\s+/g, '').length,
        els: p.children.length,
      }));
      return { blob, pages: pages.length, width: pageW, height: pageH, debug };
    } finally {
      host.remove();
    }
  };

  /** 预览：返回 {pages, host}（用于让用户确认后再导出） */
  DocxRender.preview = async function (arrayBuffer, host, opts) {
    opts = opts || {};
    const setup = await readPageSetup(arrayBuffer);
    await document.fonts.ready;
    await window.docx.renderAsync(arrayBuffer, host, null, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      breakPages: false,
      ignoreLastRenderedPageBreak: true,
      experimental: true,
      useBase64URL: true,
      renderHeaders: true,
      renderFooters: true,
    });
    const source = host.querySelector('section.docx');
    if (!source) throw new Error('docx 渲染失败');
    source.style.width = setup.wPx + 'px';
    source.style.boxSizing = 'border-box';
    source.style.padding = setup.pad.top + 'px ' + setup.pad.right + 'px ' + setup.pad.bottom + 'px ' + setup.pad.left + 'px';
    source.style.height = 'auto';
    await new Promise(r => requestAnimationFrame(() => r()));
    const pages = paginate(source, setup.wPx, setup.hPx, setup.pad, { repeatHeader: !!opts.repeatHeader }, host);
    source.remove();
    host.innerHTML = '';
    const wrap = document.createElement('div');
    wrap.style.cssText = 'display:flex;flex-direction:column;gap:16px;align-items:center;padding:10px 0';
    pages.forEach((p, i) => {
      p.style.boxShadow = '0 2px 12px rgba(0,0,0,.15)';
      p.style.transform = 'scale(' + (opts.zoom || 0.72) + ')';
      p.style.transformOrigin = 'top center';
      p.style.marginBottom = (-setup.hPx * (1 - (opts.zoom || 0.72))) + 'px';
      wrap.appendChild(p);
    });
    host.appendChild(wrap);
    return { pages: pages.length, setup };
  };

  SP.DocxRender = DocxRender;
})(window.SP);
