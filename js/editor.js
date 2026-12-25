/* ============================================================
   editor.js — 可视化页面工作台
   支持：整理/删除/提取/旋转/裁剪/编辑文字/签名/涂黑/高亮/注释
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';
  const { PDFDocument, degrees } = window.PDFLib;

  const Editor = {};

  /**
   * mount(host, cfg)
   * cfg = {
   *   bytes, filename, mode,          // mode: organize|delete|extract|rotate|crop|edit|sign|redact|annotate
   *   onClose(),                      // 返回按钮
   *   onDone(files)                   // 导出完成
   * }
   */
  Editor.mount = async function (host, cfg) {
    const mode = cfg.mode || 'organize';
    const srcBytes = cfg.bytes;
    const displayScale = 0.92;

    const state = {
      pages: [],          // {index, rot, removed, crop, anns:[]}
      current: null,      // 当前绘画工具
      color: '#ff3b30',
      stroke: 1.0,
      opacity: 0.35,
      size: 18,
      fontScale: 1,
      textDraft: '',
      sigDataUrl: null,
      annotationOnly: mode,
      protect: null,
    };

    host.innerHTML = '';
    const wrap = SP.el('div', { class: 'workbench' });
    const left = SP.el('div');
    const right = SP.el('div', { class: 'pside' });
    wrap.appendChild(left); wrap.appendChild(right);
    host.appendChild(wrap);

    const canvasWrap = SP.el('div', { class: 'canvas-wrap' });
    left.appendChild(canvasWrap);

    /* ---------- 读取 PDF ---------- */
    const pdfDoc = await SP.openPdf(srcBytes);
    const total = pdfDoc.numPages;

    // 打开 pdf-lib 文档用于导出（保留原页面）
    const libDoc = await PDFDocument.load(srcBytes, { ignoreEncryption: true }).catch(async e => {
      throw new Error('该 PDF 已加密，请先用「解锁 PDF」移除密码：' + e.message);
    });

    for (let i = 0; i < total; i++) {
      state.pages.push({ index: i, rot: 0, removed: false, crop: null, anns: [] });
    }

    const pageEls = [];

    const buildPageDom = (p, canvas) => {
      const box = SP.el('div', { class: 'pagebox' });
      // stage 精确包住 canvas，让叠加层坐标与画布一一对应
      const stage = SP.el('div', { class: 'stage' });
      const badge = SP.el('div', { class: 'pbadge', text: '第 ' + (p.index + 1) + ' 页' });
      const del = SP.el('button', { class: 'pdel', title: '删除 / 恢复', text: '×' });
      const overlay = SP.el('div', { class: 'overlay' });
      stage.appendChild(canvas); stage.appendChild(badge); stage.appendChild(del); stage.appendChild(overlay);
      box.appendChild(stage);
      del.addEventListener('click', () => {
        p.removed = !p.removed;
        box.classList.toggle('removed', p.removed);
        updateStats();
      });

      // 页面下方小工具条
      const bar = SP.el('div', { class: 'thumb-tools' });
      const mk = (label, fn, title) => {
        const b = SP.el('button', { class: 'btn ghost sm', text: label, title: title || label });
        b.addEventListener('click', ev => { ev.stopPropagation(); fn(); });
        return b;
      };
      bar.appendChild(mk('← 前移', () => move(p, -1)));
      bar.appendChild(mk('后移 →', () => move(p, 1)));
      bar.appendChild(mk('↻ 90°', () => rotateOne(p)));
      const idxLabel = SP.el('span', { class: 'kbd', text: '#' + (p.index + 1) });
      bar.appendChild(idxLabel);
      box.appendChild(bar);

      // 拖动排序
      box.draggable = true;
      box.addEventListener('dragstart', e => { e.dataTransfer.setData('text/plain', String(p.index)); box.style.opacity = '.5'; });
      box.addEventListener('dragend', () => { box.style.opacity = '1'; });
      box.addEventListener('dragover', e => e.preventDefault());
      box.addEventListener('drop', e => {
        e.preventDefault();
        const from = parseInt(e.dataTransfer.getData('text/plain'), 10);
        if (isNaN(from)) return;
        const fromIdx = state.pages.findIndex(x => x.index === from);
        const toIdx = state.pages.indexOf(p);
        if (fromIdx < 0 || toIdx < 0 || fromIdx === toIdx) return;
        const [item] = state.pages.splice(fromIdx, 1);
        state.pages.splice(toIdx, 0, item);
        renderAll();
      });

      // 叠加交互
      bindOverlay(overlay, p, box, canvas);
      return { box, overlay, canvas };
    };

    const move = (p, dir) => {
      const i = state.pages.indexOf(p);
      const j = i + dir;
      if (j < 0 || j >= state.pages.length) return;
      [state.pages[i], state.pages[j]] = [state.pages[j], state.pages[i]];
      renderAll();
    };

    const rotateOne = p => {
      p.rot = (p.rot + 90) % 360;
      const el = pageEls.find(e => e.p === p);
      if (el) el.canvas.style.transform = 'rotate(' + p.rot + 'deg)';
    };

    /* ---------- 叠加层交互 ---------- */
    let dragStart = null, dragPreview = null;

    function overlayPoint(overlay, ev) {
      const r = overlay.getBoundingClientRect();
      return {
        x: Math.max(0, Math.min(r.width, ev.clientX - r.left)),
        y: Math.max(0, Math.min(r.height, ev.clientY - r.top)),
        w: r.width, h: r.height,
      };
    }

    function bindOverlay(overlay, p, box, canvas) {
      const rectTools = ['crop', 'redact', 'highlight', 'underline', 'stroke', 'rect', 'ellipse'];
      const clickTools = ['text', 'image', 'sign', 'stamp'];

      overlay.addEventListener('pointerdown', ev => {
        if (!state.current) return;
        const pt = overlayPoint(overlay, ev);
        if (clickTools.includes(state.current)) {
          addClickAnnotation(p, box, overlay, state.current, pt, ev);
          return;
        }
        if (!rectTools.includes(state.current)) return;
        dragStart = pt;
        dragPreview = SP.el('div', { class: 'ov-item' });
        Object.assign(dragPreview.style, { left: pt.x + 'px', top: pt.y + 'px', width: '0px', height: '0px', opacity: '0.8' });
        overlay.appendChild(dragPreview);
        try { overlay.setPointerCapture(ev.pointerId); } catch (e) { /* 合成事件/无指针时忽略 */ }
      });

      overlay.addEventListener('pointermove', ev => {
        if (!dragStart || !dragPreview) return;
        const pt = overlayPoint(overlay, ev);
        const x = Math.min(pt.x, dragStart.x), y = Math.min(pt.y, dragStart.y);
        const w = Math.abs(pt.x - dragStart.x), h = Math.abs(pt.y - dragStart.y);
        Object.assign(dragPreview.style, { left: x + 'px', top: y + 'px', width: w + 'px', height: h + 'px' });
      });

      overlay.addEventListener('pointerup', ev => {
        if (!dragStart || !dragPreview) return;
        const pt = overlayPoint(overlay, ev);
        const rect = {
          x: Math.min(pt.x, dragStart.x) / pt.w,
          y: Math.min(pt.y, dragStart.y) / pt.h,
          w: Math.abs(pt.x - dragStart.x) / pt.w,
          h: Math.abs(pt.y - dragStart.y) / pt.h,
        };
        dragPreview.remove();
        dragPreview = null; dragStart = null;
        if (rect.w * rect.h < 0.002) return;
        if (state.current === 'crop') {
          p.crop = { x: rect.x, y: rect.y, w: rect.w, h: rect.h };
        } else {
          p.anns.push({ type: state.current, rect, color: state.color, opacity: state.opacity, stroke: state.stroke });
        }
        renderAll();
      });
    }

    function addClickAnnotation(p, box, overlay, type, pt, ev) {
      if (type === 'text') {
        const text = state.textDraft || '文本';
        p.anns.push({
          type: 'text', text,
          x: pt.x / pt.w, y: pt.y / pt.h,
          size: state.size, color: state.color, rot: 0, w: 0.5, h: 0.06,
        });
      } else if (type === 'sign') {
        if (!state.sigDataUrl) { SP.toast('请先在右侧手写签名', 'err'); return; }
        p.anns.push({ type: 'image', dataUrl: state.sigDataUrl, x: pt.x / pt.w, y: pt.y / pt.h, w: 0.35, h: 0.12, opacity: 1 });
      } else if (type === 'image') {
        if (!state.uploadedImage) { SP.toast('请先上传要插入的图片', 'err'); return; }
        p.anns.push({ type: 'image', dataUrl: state.uploadedImage, x: pt.x / pt.w, y: pt.y / pt.h, w: 0.4, h: 0.3, opacity: 1 });
      } else if (type === 'stamp') {
        p.anns.push({ type: 'text', text: state.textDraft || '已批准', x: pt.x / pt.w, y: pt.y / pt.h, size: 22, color: state.color, rot: -12 });
      }
      renderAll();
    }

    /* ---------- 渲染 ---------- */
    async function renderAll() {
      canvasWrap.innerHTML = '';
      pageEls.length = 0;
      for (const p of state.pages) {
        const { canvas } = await SP.renderPdfPage(pdfDoc, p.index + 1, { scale: displayScale, rotation: 0 });
        const { box, overlay } = buildPageDom(p, canvas);
        box.classList.toggle('removed', p.removed);
        canvasWrap.appendChild(box);
        pageEls.push({ p, canvas, overlay, box });
        // 还原标注
        p.anns.forEach((a, ai) => {
          const d = annotationDom(a, p, overlay, () => { p.anns.splice(ai, 1); renderAll(); });
          if (d) overlay.appendChild(d);
        });
        if (p.crop) {
          const c = SP.el('div', { class: 'ov-item', style: {
            left: (p.crop.x * 100) + '%', top: (p.crop.y * 100) + '%',
            width: (p.crop.w * 100) + '%', height: (p.crop.h * 100) + '%',
            borderStyle: 'dashed', background: 'rgba(47,107,255,.10)', borderColor: '#2f6bff',
          } });
          c.title = '双击取消裁剪';
          c.addEventListener('dblclick', () => { p.crop = null; renderAll(); });
          overlay.appendChild(c);
        }
      }
      updateStats();
    }

    function annotationDom(a, p, overlay, onRemove) {
      const style = {
        left: (a.rect ? a.rect.x : a.x) * 100 + '%',
        top: (a.rect ? a.rect.y : a.y) * 100 + '%',
        width: (a.rect ? a.rect.w : a.w || 0.4) * 100 + '%',
        height: (a.rect ? a.rect.h : a.h || 0.05) * 100 + '%',
      };
      const d = SP.el('div', { class: 'ov-item' });
      Object.assign(d.style, style);
      d.title = '双击删除';
      if (a.type === 'text') {
        d.style.background = 'transparent';
        d.style.border = '1px dashed rgba(255,59,48,.5)';
        d.style.whiteSpace = 'pre';
        d.style.height = 'auto';
        d.style.fontSize = Math.max(9, a.size) + 'px';
        d.style.color = a.color;
        d.style.lineHeight = '1.3';
        d.textContent = a.text;
      } else if (a.type === 'image') {
        d.style.border = '1px dashed rgba(47,107,255,.6)';
        const img = SP.el('img', { src: a.dataUrl, style: { width: '100%', height: '100%', objectFit: 'contain', display: 'block' } });
        d.appendChild(img);
      } else if (a.type === 'redact') {
        d.style.background = '#000';
        d.style.border = 'none';
        d.style.opacity = '1';
      } else if (a.type === 'highlight') {
        d.style.background = 'rgba(255,214,0,.45)';
        d.style.border = 'none';
      } else if (a.type === 'underline') {
        d.style.background = 'transparent';
        d.style.border = 'none';
        d.style.borderBottom = '2px solid ' + a.color;
        d.style.height = '0px';
      } else if (a.type === 'stroke') {
        d.style.background = a.color;
        d.style.border = 'none';
        d.style.opacity = String(a.opacity);
      } else if (a.type === 'rect' || a.type === 'ellipse') {
        d.style.background = 'transparent';
        d.style.border = (a.stroke || 1.5) + 'px solid ' + a.color;
        if (a.type === 'ellipse') d.style.borderRadius = '50%';
      }
      d.addEventListener('dblclick', e => { e.stopPropagation(); onRemove(); });
      return d;
    }

    function updateStats() {
      const kept = state.pages.filter(p => !p.removed).length;
      if (statsEl) statsEl.textContent = `共 ${state.pages.length} 页 · 保留 ${kept} 页 · 删除 ${state.pages.length - kept} 页 · 标注 ${state.pages.reduce((n, p) => n + p.anns.length, 0)} 个`;
    }

    /* ---------- 侧栏 ---------- */
    const statsEl = SP.el('div', { class: 'statline' });

    const toolGroups = {
      organize: [['', '翻页/拖动排序；× 删除页面；↻ 旋转'], ['', '']],
      delete: [['', '点击 × 标记要删除的页面']],
      extract: [['', '点击 × 标记要保留以外（取消）的页面']],
      rotate: [['', '点击页面下方 ↻ 旋转，或使用下方“全部旋转”']],
      crop: [['crop', '拖拽框选保留区域']],
      edit: [['text', '点击添加文字'], ['image', '点击插入图片']],
      sign: [['sign', '点击放置签名'], ['stamp', '点击放置印章']],
      redact: [['redact', '拖拽涂抹要遮盖的区域']],
      annotate: [['highlight', '拖拽高亮'], ['underline', '拖拽下划线'], ['stroke', '拖拽自由色块'], ['rect', '拖拽矩形框'], ['text', '点击加文字']],
    };

    const tools = toolGroups[mode] || toolGroups.organize;

    const panel = SP.el('div', { class: 'panel' });
    panel.appendChild(SP.el('h3', { text: '操作工具' }));
    const toolRow = SP.el('div', { class: 'chips' });
    tools.forEach(([key, desc]) => {
      if (!key) return;
      const labels = { crop: '裁剪框', text: '文字', image: '图片', sign: '签名', stamp: '印章', redact: '涂黑', highlight: '高亮', underline: '下划线', stroke: '色块', rect: '矩形' };
      const c = SP.el('button', { class: 'chip', text: labels[key] || key });
      c.addEventListener('click', () => {
        state.current = key;
        SP.$$('.chip', toolRow).forEach(x => x.classList.remove('on'));
        c.classList.add('on');
      });
      toolRow.appendChild(c);
    });
    panel.appendChild(toolRow);
    panel.appendChild(SP.el('p', { class: 'hint', text: (tools[0] && tools[0][1]) || '' }));

    // 通用属性
    const common = SP.el('div', { class: 'opts', style: { marginTop: '12px' } });
    const colorField = SP.el('div', { class: 'field' }, [SP.el('label', { text: '颜色' })]);
    const colorInp = SP.el('input', { type: 'color', value: '#ff3b30', style: { width: '100%', height: '38px', border: 'none', background: 'transparent' } });
    colorInp.addEventListener('input', () => { state.color = colorInp.value; });
    colorField.appendChild(colorInp);
    common.appendChild(colorField);

    const sizeField = SP.el('div', { class: 'field' }, [SP.el('label', { text: '文字大小' })]);
    const sizeInp = SP.el('input', { type: 'range', min: 8, max: 72, value: 18 });
    const sizeVal = SP.el('small', { text: '18 pt' });
    sizeInp.addEventListener('input', () => { state.size = +sizeInp.value; sizeVal.textContent = sizeInp.value + ' pt'; });
    sizeField.appendChild(sizeInp); sizeField.appendChild(sizeVal);
    common.appendChild(sizeField);

    const opField = SP.el('div', { class: 'field' }, [SP.el('label', { text: '透明度' })]);
    const opInp = SP.el('input', { type: 'range', min: 5, max: 100, value: 35 });
    opInp.addEventListener('input', () => { state.opacity = opInp.value / 100; });
    opField.appendChild(opInp);
    common.appendChild(opField);
    panel.appendChild(common);

    // 文字草稿
    if (mode === 'edit' || mode === 'annotate' || mode === 'sign') {
      const tf = SP.el('div', { class: 'field', style: { marginTop: '12px' } }, [SP.el('label', { text: '要插入的文字 / 印章内容' })]);
      const ti = SP.el('input', { type: 'text', placeholder: '例如：已审核 / 张三 2025-01-01' });
      ti.addEventListener('input', () => { state.textDraft = ti.value; });
      tf.appendChild(ti);
      panel.appendChild(tf);
    }

    // 图片上传
    if (mode === 'edit' || mode === 'sign') {
      const imgField = SP.el('div', { class: 'field', style: { marginTop: '10px' } }, [SP.el('label', { text: '插入图片 / 签章图' })]);
      const imgBtn = SP.el('button', { class: 'btn ghost sm', text: '选择图片…' });
      imgBtn.addEventListener('click', async () => {
        const files = await SP.pickFiles('image/*', false);
        if (!files.length) return;
        state.uploadedImage = await SP.readDataURL(files[0]);
        SP.toast('图片已就绪，点击页面放置');
      });
      imgField.appendChild(imgBtn);
      panel.appendChild(imgField);
    }

    // 签名板
    if (mode === 'sign') {
      const sp = SP.el('div', { class: 'field', style: { marginTop: '12px' } }, [SP.el('label', { text: '手写签名' })]);
      const pad = SP.el('canvas', { class: 'sigpad', width: 240, height: 110 });
      const pctx = pad.getContext('2d');
      pctx.lineWidth = 2.2; pctx.lineCap = 'round'; pctx.strokeStyle = '#111';
      let drawing = false;
      const pos = ev => {
        const r = pad.getBoundingClientRect();
        return { x: (ev.clientX - r.left) * (pad.width / r.width), y: (ev.clientY - r.top) * (pad.height / r.height) };
      };
      pad.addEventListener('pointerdown', ev => { drawing = true; const p = pos(ev); pctx.beginPath(); pctx.moveTo(p.x, p.y); });
      pad.addEventListener('pointermove', ev => { if (!drawing) return; const p = pos(ev); pctx.lineTo(p.x, p.y); pctx.stroke(); });
      pad.addEventListener('pointerup', () => { drawing = false; });
      pad.addEventListener('pointerleave', () => { drawing = false; });
      sp.appendChild(pad);
      const row = SP.el('div', { class: 'actions', style: { marginTop: '8px' } });
      const clear = SP.el('button', { class: 'btn ghost sm', text: '清除' });
      const use = SP.el('button', { class: 'btn sm', text: '使用签名' });
      clear.addEventListener('click', () => pctx.clearRect(0, 0, pad.width, pad.height));
      use.addEventListener('click', () => {
        const tmp = document.createElement('canvas');
        tmp.width = pad.width; tmp.height = pad.height;
        tmp.getContext('2d').drawImage(pad, 0, 0);
        // 裁掉透明边
        const data = tmp.getContext('2d').getImageData(0, 0, tmp.width, tmp.height).data;
        let minX = tmp.width, minY = tmp.height, maxX = 0, maxY = 0, any = false;
        for (let y = 0; y < tmp.height; y++) for (let x = 0; x < tmp.width; x++) {
          if (data[(y * tmp.width + x) * 4 + 3] > 12) {
            any = true;
            if (x < minX) minX = x; if (x > maxX) maxX = x;
            if (y < minY) minY = y; if (y > maxY) maxY = y;
          }
        }
        if (!any) { SP.toast('请先签名', 'err'); return; }
        const cut = document.createElement('canvas');
        cut.width = maxX - minX + 8; cut.height = maxY - minY + 8;
        cut.getContext('2d').drawImage(tmp, minX - 4, minY - 4, cut.width, cut.height, 0, 0, cut.width, cut.height);
        state.sigDataUrl = cut.toDataURL('image/png');
        state.current = 'sign';
        SP.$$('.chip', toolRow).forEach(x => x.classList.remove('on'));
        SP.toast('签名已就绪，点击页面放置');
      });
      row.appendChild(clear); row.appendChild(use);
      sp.appendChild(row);
      panel.appendChild(sp);
    }

    right.appendChild(panel);

    /* ---------- 页面操作 ---------- */
    const pagePanel = SP.el('div', { class: 'panel' });
    pagePanel.appendChild(SP.el('h3', { text: '页面批量操作' }));
    const btns = SP.el('div', { class: 'thumb-tools' });
    const mkBtn = (label, fn) => {
      const b = SP.el('button', { class: 'btn ghost sm', text: label });
      b.addEventListener('click', fn);
      btns.appendChild(b);
    };
    mkBtn('全部保留', () => { state.pages.forEach(p => p.removed = false); renderAll(); });
    mkBtn('全部删除', () => { state.pages.forEach(p => p.removed = true); renderAll(); });
    mkBtn('反转顺序', () => { state.pages.reverse(); renderAll(); });
    mkBtn('全部 ↻90°', () => { state.pages.forEach(p => p.rot = (p.rot + 90) % 360); renderAll(); });
    mkBtn('全部清空标注', () => { state.pages.forEach(p => { p.anns = []; p.crop = null; }); renderAll(); });
    pagePanel.appendChild(btns);

    // 按页码范围批量删除
    const rangeRow = SP.el('div', { class: 'field', style: { marginTop: '12px' } }, [
      SP.el('label', { text: '按页码删除 / 保留（例：1-3,5）' }),
    ]);
    const rangeInp = SP.el('input', { type: 'text', placeholder: '1-3,5' });
    rangeRow.appendChild(rangeInp);
    const rBtns = SP.el('div', { class: 'thumb-tools' });
    const delRange = SP.el('button', { class: 'btn ghost sm', text: '删除这些页' });
    delRange.addEventListener('click', () => {
      const idx = SP.parseRanges(rangeInp.value, state.pages.length);
      if (!idx || !idx.length) { SP.toast('请输入有效页码范围', 'err'); return; }
      idx.forEach(i => { if (state.pages[i]) state.pages[i].removed = true; });
      renderAll();
    });
    const keepRange = SP.el('button', { class: 'btn ghost sm', text: '只保留这些页' });
    keepRange.addEventListener('click', () => {
      const set = SP.parseRanges(rangeInp.value, state.pages.length);
      if (!set || !set.length) { SP.toast('请输入有效页码范围', 'err'); return; }
      state.pages.forEach((p, i) => { p.removed = !set.includes(i); });
      renderAll();
    });
    rBtns.appendChild(delRange); rBtns.appendChild(keepRange);
    rangeRow.appendChild(rBtns);
    pagePanel.appendChild(rangeRow);

    pagePanel.appendChild(statsEl);

    const expRow = SP.el('div', { class: 'actions', style: { marginTop: '14px' } });
    const expBtn = SP.el('button', { class: 'btn primary', text: '生成 PDF' });
    expBtn.addEventListener('click', () => exportPdf());
    expRow.appendChild(expBtn);
    pagePanel.appendChild(expRow);
    pagePanel.appendChild(SP.el('p', { class: 'hint', text: '所有编辑操作在浏览器内完成，原始文件不会自动上传。' }));
    right.appendChild(pagePanel);

    /* ---------- 导出 ---------- */
    async function exportPdf() {
      try {
        expBtn.disabled = true; expBtn.textContent = '正在生成…';
        let pages = state.pages.filter(p => !p.removed);
        if (mode === 'extract') pages = state.pages.filter(p => p.removed);
        if (!pages.length) { SP.toast('没有可导出的页面', 'err'); return; }

        const out = await PDFDocument.create();
        const order = pages.map(p => p.index);
        const copied = await out.copyPages(libDoc, order);
        copied.forEach((pg, i) => {
          const meta = pages[i];
          out.addPage(pg);
          if (meta.rot) {
            const cur = pg.getRotation().angle || 0;
            pg.setRotation(degrees((cur + meta.rot) % 360));
          }
          if (meta.crop) {
            const { width, height } = pg.getSize();
            pg.setCropBox(meta.crop.x * width, (1 - meta.crop.y - meta.crop.h) * height, meta.crop.w * width, meta.crop.h * height);
          }
        });

        // 绘制标注
        for (let i = 0; i < pages.length; i++) {
          const meta = pages[i];
          const page = out.getPage(i);
          const { width, height } = page.getSize();
          for (const a of meta.anns) {
            if (a.type === 'text') {
              await SP.Pdf.drawTextOnPage(out, page, a.text, {
                x: a.x * width, y: (1 - a.y) * height, size: a.size || 18,
                color: a.color || '#000000', rotate: a.rot || 0,
                opacity: a.opacity == null ? 1 : a.opacity,
              });
            } else if (a.type === 'image') {
              const bytes = await (await fetch(a.dataUrl)).arrayBuffer();
              const img = await out.embedPng(new Uint8Array(bytes));
              const w = a.w * width, h = a.h * height;
              page.drawImage(img, {
                x: a.x * width, y: (1 - a.y - a.h) * height, width: w, height: h,
                opacity: a.opacity == null ? 1 : a.opacity,
              });
            } else if (a.type === 'redact') {
              page.drawRectangle({
                x: a.rect.x * width, y: (1 - a.rect.y - a.rect.h) * height,
                width: a.rect.w * width, height: a.rect.h * height,
                color: window.PDFLib.rgb(0, 0, 0), opacity: 1,
              });
            } else if (a.type === 'highlight') {
              page.drawRectangle({
                x: a.rect.x * width, y: (1 - a.rect.y - a.rect.h) * height,
                width: a.rect.w * width, height: a.rect.h * height,
                color: window.PDFLib.rgb(1, 0.84, 0), opacity: 0.38,
              });
            } else if (a.type === 'underline') {
              page.drawRectangle({
                x: a.rect.x * width, y: (1 - a.rect.y - a.rect.h) * height,
                width: a.rect.w * width, height: Math.max(1, a.rect.h * height * 0.12),
                color: hexToRgbLib(a.color), opacity: 1,
              });
            } else if (a.type === 'stroke') {
              page.drawRectangle({
                x: a.rect.x * width, y: (1 - a.rect.y - a.rect.h) * height,
                width: a.rect.w * width, height: a.rect.h * height,
                color: hexToRgbLib(a.color), opacity: a.opacity || 0.35,
              });
            } else if (a.type === 'rect' || a.type === 'ellipse') {
              const opt = {
                x: a.rect.x * width, y: (1 - a.rect.y - a.rect.h) * height,
                width: a.rect.w * width, height: a.rect.h * height,
                borderColor: hexToRgbLib(a.color), borderWidth: 2, opacity: 0, borderOpacity: 1,
              };
              if (a.type === 'rect') page.drawRectangle(opt);
              else page.drawEllipse({ x: opt.x + opt.width / 2, y: opt.y + opt.height / 2, xScale: opt.width / 2, yScale: opt.height / 2, borderColor: hexToRgbLib(a.color), borderWidth: 2 });
            }
          }
        }

        out.setProducer('Local PDF Toolbox');
        out.setCreator('Local PDF Toolbox');
        const bytes = await out.save({ useObjectStreams: true });
        const base = SP.stripExt(cfg.filename || 'document');
        const suffix = { organize: '-已整理', delete: '-已删页', extract: '-已提取', rotate: '-已旋转', crop: '-已裁剪', edit: '-已编辑', sign: '-已签名', redact: '-已涂黑', annotate: '-已批注' }[mode] || '-output';
        const files = [{ name: base + suffix + '.pdf', blob: new Blob([bytes], { type: 'application/pdf' }) }];
        cfg.onDone && cfg.onDone(files);
      } catch (e) {
        console.error(e);
        SP.toast('生成失败：' + e.message, 'err');
      } finally {
        expBtn.disabled = false; expBtn.textContent = '生成 PDF';
      }
    }

    function hexToRgbLib(hex) {
      const c = SP.Pdf.hexToRgb(hex);
      return window.PDFLib.rgb(c[0], c[1], c[2]);
    }

    if (total > 0) await renderAll();
  };

  SP.Editor = Editor;
})(window.SP);
