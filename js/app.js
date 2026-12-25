/* ============================================================
   app.js — 路由、首页、工具工作流、自定义界面（工作台/阅读器/对话/表单）
   ============================================================ */
(function (SP) {
  'use strict';
  const app = document.getElementById('app');
  const state = { files: [], tool: null, busy: false };

  /* ---------------- 主题 ---------------- */
  const THEME_KEY = 'sp_theme';
  function applyTheme() {
    const dark = localStorage.getItem(THEME_KEY) === 'dark';
    document.body.classList.toggle('dark', dark);
    window.__dark = dark;
  }
  document.getElementById('themeBtn').addEventListener('click', () => {
    const dark = localStorage.getItem(THEME_KEY) === 'dark';
    localStorage.setItem(THEME_KEY, dark ? 'light' : 'dark');
    applyTheme();
  });
  applyTheme();

  /* ---------------- 首页 ---------------- */
  function renderHome() {
    document.title = '本地 PDF 工具箱 — 在浏览器中处理 PDF 与 Office 文档';
    app.innerHTML = '';
    const hero = SP.el('section', { class: 'hero' });
    hero.appendChild(SP.el('h1', {}, [
      document.createTextNode('所有 PDF 工具，'),
      SP.el('em', { text: '本地优先' }),
      document.createTextNode(' 随手用'),
    ]));
    hero.appendChild(SP.el('p', { text: '转换、合并、压缩、OCR、编辑、签名、加密解密与 AI 辅助，常用文档工具集中在浏览器里，无需注册。' }));
    const badges = SP.el('div', { class: 'badges' }, [
      SP.el('span', { class: 'badge', text: '浏览器内处理' }),
      SP.el('span', { class: 'badge', text: '支持批量与多页' }),
      SP.el('span', { class: 'badge', text: '无需注册登录' }),
      SP.el('span', { class: 'badge', text: '现代浏览器可用' }),
    ]);
    hero.appendChild(badges);

    // 拖放 / 选择
    const dz = SP.el('div', { class: 'dropzone', id: 'dz' });
    dz.appendChild(SP.el('div', { class: 'dz-icon', text: '📄' }));
    dz.appendChild(SP.el('h3', { text: '把文件拖到这里' }));
    dz.appendChild(SP.el('p', { text: '支持 PDF、Word、Excel、PPT、图片、TXT、EPUB、ZIP 等 —— 放进来后选择要做的操作' }));
    const dzActions = SP.el('div', { class: 'dz-actions' });
    const btnPick = SP.el('button', { class: 'btn primary lg', text: '选择文件' });
    btnPick.addEventListener('click', async () => {
      const files = await SP.pickFiles('', true);
      if (files.length) openWithFiles(files);
    });
    dzActions.appendChild(btnPick);
    dzActions.appendChild(SP.el('button', { class: 'btn ghost lg', text: '合并 PDF', onclick: () => location.hash = '#/t/merge-pdf' }));
    dz.appendChild(dzActions);
    hero.appendChild(dz);
    app.appendChild(hero);

    // 搜索 + 分类
    const sec = SP.el('section', { class: 'section' });
    const head = SP.el('div', { class: 'section-head' });
    const ttl = SP.el('div', {}, [SP.el('h2', { text: '全部工具' }), SP.el('p', { text: SP.T.tools.length + ' 个工具 · 按任务分类' })]);
    head.appendChild(ttl);
    const sb = SP.el('div', { class: 'searchbox' }, [
      SP.el('span', { text: '🔍' }),
      SP.el('input', { type: 'search', placeholder: '搜索工具，例如：压缩 / OCR / 签名', id: 'toolSearch' }),
    ]);
    head.appendChild(sb);
    sec.appendChild(head);

    const gridHost = SP.el('div');
    sec.appendChild(gridHost);
    app.appendChild(sec);

    const drawGrid = (q) => {
      gridHost.innerHTML = '';
      SP.T.CATS.forEach(cat => {
        const items = SP.T.byCat(cat.id).filter(t => !q || (t.name + t.desc + t.id).toLowerCase().includes(q.toLowerCase()));
        if (!items.length) return;
        const h = SP.el('div', { class: 'section-head', style: { marginTop: '22px' } }, [
          SP.el('div', {}, [SP.el('h2', { text: cat.name, style: { fontSize: '18px' } }), SP.el('p', { text: cat.desc })]),
        ]);
        gridHost.appendChild(h);
        const grid = SP.el('div', { class: 'grid' });
        items.forEach(t => {
          const card = SP.el('button', { class: 'card', 'data-id': t.id, onclick: () => location.hash = '#/t/' + t.id });
          card.appendChild(SP.el('div', { class: 'ico', text: t.icon || '📄' }));
          card.appendChild(SP.el('h4', { text: t.name }));
          card.appendChild(SP.el('p', { text: t.desc }));
          card.appendChild(SP.el('span', { class: 'tag free', text: '浏览器内处理' }));
          grid.appendChild(card);
        });
        gridHost.appendChild(grid);
      });
      if (!gridHost.children.length) gridHost.appendChild(SP.el('div', { class: 'grid-empty', text: '没有匹配的工具' }));
    };
    drawGrid('');
    const inp = document.getElementById('toolSearch');
    inp.addEventListener('input', () => drawGrid(inp.value.trim()));

    // 拖放绑定
    bindDrop(dz, files => openWithFiles(files));
    bindDrop(document.body, files => openWithFiles(files));
  }

  function bindDrop(el, cb) {
    let depth = 0;
    el.addEventListener('dragenter', e => { e.preventDefault(); depth++; el.classList.add('drag'); });
    el.addEventListener('dragover', e => { e.preventDefault(); });
    el.addEventListener('dragleave', e => { e.preventDefault(); if (--depth <= 0) { depth = 0; el.classList.remove('drag'); } });
    el.addEventListener('drop', e => {
      e.preventDefault(); depth = 0; el.classList.remove('drag');
      const files = Array.from(e.dataTransfer.files || []);
      if (files.length) cb(files);
    });
  }

  /** 首页拖入文件 → 推荐工具 */
  async function openWithFiles(files) {
    const ext = SP.extOf(files[0].name);
    let toolId = 'merge-pdf';
    if (ext === 'pdf') toolId = files.length > 1 ? 'merge-pdf' : 'pdf-to-word';
    else if (/^(docx?|rtf|odt)$/.test(ext)) toolId = 'word-to-pdf';
    else if (/^(xlsx?|csv|ods)$/.test(ext)) toolId = 'excel-to-pdf';
    else if (/^(pptx?|odp)$/.test(ext)) toolId = 'ppt-to-pdf';
    else if (/^(png|jpe?g|webp|gif|bmp|tiff?|heic|avif)$/.test(ext)) toolId = 'jpg-to-pdf';
    else if (ext === 'txt' || ext === 'md') toolId = 'txt-to-pdf';
    else if (ext === 'epub') toolId = 'epub-to-pdf';
    else if (ext === 'zip') toolId = 'zip-to-pdf';
    sessionStorage.setItem('sp_pending_files', JSON.stringify(files.map(f => ({ name: f.name, size: f.size, type: f.type }))));
    pendingFiles = files;
    location.hash = '#/t/' + toolId;
  }
  let pendingFiles = null;

  /* ---------------- 工具页 ---------------- */
  function renderTool(tool) {
    state.tool = tool;
    state.files = pendingFiles ? pendingFiles.slice() : [];
    pendingFiles = null;
    document.title = tool.name + ' — 本地 PDF 工具箱';
    app.innerHTML = '';
    const ws = SP.el('div', { class: 'workspace' });

    const head = SP.el('div', { class: 'ws-head' });
    const back = SP.el('button', { class: 'back', text: '←', title: '返回', onclick: () => location.hash = '#/' });
    head.appendChild(back);
    const titleBox = SP.el('div', { class: 'ws-title' }, [
      SP.el('h2', { text: (tool.icon || '📄') + ' ' + tool.name }),
      SP.el('p', { text: tool.desc }),
    ]);
    head.appendChild(titleBox);
    ws.appendChild(head);

    const content = SP.el('div');
    ws.appendChild(content);
    app.appendChild(ws);

    const isWorkbench = tool.ui === 'workbench';
    const isReader = tool.ui === 'reader';
    const isChat = tool.ui === 'chat';
    const isForm = tool.ui === 'form';

    /* 上传面板 */
    const uploadPanel = SP.el('div', { class: 'panel' });
    const dz = SP.el('div', { class: 'dropzone compact' });
    dz.appendChild(SP.el('div', { class: 'dz-icon', text: '⬆️', style: { fontSize: '28px' } }));
    dz.appendChild(SP.el('h3', { text: '拖入' + (tool.multiple ? '文件（可多选）' : '文件') + ' 或点击选择' }));
    dz.appendChild(SP.el('p', { text: '支持格式：' + (tool.accept || '不限') }));
    const pickBtn = SP.el('button', { class: 'btn primary', text: '选择文件' });
    dz.appendChild(pickBtn);
    uploadPanel.appendChild(dz);
    const fileList = SP.el('div', { class: 'filelist' });
    uploadPanel.appendChild(fileList);
    content.appendChild(uploadPanel);

    /* 选项面板 */
    const optPanel = SP.el('div', { class: 'panel hidden' });
    const optGrid = SP.el('div', { class: 'opts' });
    optPanel.appendChild(optGrid);
    const actionRow = SP.el('div', { class: 'actions', style: { marginTop: '16px' } });
    const runBtn = SP.el('button', { class: 'btn primary lg', text: '开始处理' });
    const resetBtn = SP.el('button', { class: 'btn ghost', text: '清空文件' });
    actionRow.appendChild(runBtn); actionRow.appendChild(resetBtn);
    optPanel.appendChild(actionRow);
    const prog = SP.el('div', { class: 'progress' }, [SP.el('i')]);
    const stat = SP.el('div', { class: 'statline' });
    optPanel.appendChild(prog);
    optPanel.appendChild(stat);
    content.appendChild(optPanel);

    /* 结果面板 */
    const resultPanel = SP.el('div', { class: 'result hidden' });
    content.appendChild(resultPanel);

    /* 工作台容器 */
    const benchHost = SP.el('div', { class: 'hidden' });
    content.appendChild(benchHost);

    const customHost = SP.el('div', { class: 'hidden' });
    content.appendChild(customHost);

    const opts = {};
    (tool.options || []).forEach(o => { opts[o.key] = o.default; });

    /* 渲染文件列表 */
    function drawFiles() {
      fileList.innerHTML = '';
      state.files.forEach((f, i) => {
        const item = SP.el('div', { class: 'fileitem' });
        item.appendChild(SP.el('div', { class: 'fi-ico', text: '📄' }));
        item.appendChild(SP.el('div', { class: 'fi-name', text: f.name }));
        item.appendChild(SP.el('div', { class: 'fi-size', text: SP.fmtSize(f.size) }));
        const x = SP.el('button', { class: 'fi-x', text: '✕', title: '移除' });
        x.addEventListener('click', () => { state.files.splice(i, 1); drawFiles(); syncVisibility(); });
        item.appendChild(x);
        fileList.appendChild(item);
      });
      syncVisibility();
    }

    function syncVisibility() {
      const has = state.files.length > 0;
      optPanel.classList.toggle('hidden', !has || isWorkbench || isReader || isChat || isForm);
      if (has && tool.multiple === false && state.files.length > 1) {
        state.files = [state.files[0]];
        drawFiles();
      }
    }

    function addFiles(list) {
      const accept = tool.accept ? String(tool.accept).toLowerCase().split(',') : null;
      const filtered = list.filter(f => {
        if (!accept) return true;
        const ext = '.' + SP.extOf(f.name);
        return accept.includes(ext);
      });
      if (filtered.length !== list.length) SP.toast('已忽略 ' + (list.length - filtered.length) + ' 个不支持的格式', 'err');
      if (!filtered.length) return;
      if (tool.multiple === false) state.files = [filtered[0]];
      else state.files = state.files.concat(filtered);
      drawFiles();
      if (isWorkbench) mountBench();
      else if (isReader) mountReader();
      else if (isChat) mountChat();
      else if (isForm) mountForm();
    }

    pickBtn.addEventListener('click', async () => {
      const files = await SP.pickFiles(SP.acceptOf(tool), tool.multiple !== false);
      if (files.length) addFiles(files);
    });
    bindDrop(dz, files => addFiles(files));
    bindDrop(document.body, files => addFiles(files));

    resetBtn.addEventListener('click', () => {
      state.files = [];
      resultPanel.classList.add('hidden');
      benchHost.classList.add('hidden');
      customHost.classList.add('hidden');
      optPanel.classList.add('hidden');
      uploadPanel.classList.remove('hidden');
      drawFiles();
    });

    /* 选项控件 */
    if (tool.options && tool.options.length) {
      tool.options.forEach(o => {
        const field = SP.el('div', { class: 'field' });
        field.appendChild(SP.el('label', { text: o.label }));
        let input;
        if (o.type === 'select') {
          input = SP.el('select');
          o.choices.forEach(c => input.appendChild(SP.el('option', { value: c.v, text: c.l, selected: c.v === o.default || '' })));
          input.value = o.default;
          input.addEventListener('change', () => { opts[o.key] = input.value; });
        } else if (o.type === 'checkbox') {
          const row = SP.el('div', { class: 'row' });
          input = SP.el('input', { type: 'checkbox' });
          input.checked = !!o.default;
          input.addEventListener('change', () => { opts[o.key] = input.checked; });
          row.appendChild(input);
          row.appendChild(SP.el('span', { text: '启用', style: { fontSize: '13px', color: 'var(--ink-2)' } }));
          field.appendChild(row);
          opts[o.key] = !!o.default;
          optGrid.appendChild(field);
          return;
        } else if (o.type === 'range') {
          input = SP.el('input', { type: 'range', min: o.min != null ? o.min : 0, max: o.max != null ? o.max : 100, step: o.step || 1, value: o.default != null ? o.default : 50 });
          const val = SP.el('small', { text: String(o.default) });
          input.addEventListener('input', () => { opts[o.key] = +input.value; val.textContent = input.value; });
          field.appendChild(input); field.appendChild(val);
          opts[o.key] = o.default;
          optGrid.appendChild(field);
          return;
        } else if (o.type === 'color') {
          input = SP.el('input', { type: 'color', value: o.default || '#333333', style: { width: '100%', height: '38px', border: 'none', background: 'transparent' } });
          input.addEventListener('input', () => { opts[o.key] = input.value; });
        } else if (o.type === 'number') {
          input = SP.el('input', { type: 'number', value: o.default != null ? o.default : '', min: o.min, max: o.max });
          input.addEventListener('input', () => { opts[o.key] = input.value === '' ? '' : +input.value; });
        } else {
          input = SP.el('input', { type: 'text', value: o.default != null ? o.default : '', placeholder: o.placeholder || '' });
          input.addEventListener('input', () => { opts[o.key] = input.value; });
        }
        field.appendChild(input);
        if (o.hint) field.appendChild(SP.el('small', { text: o.hint }));
        optGrid.appendChild(field);
      });
    }

    /* 运行 */
    runBtn.addEventListener('click', async () => {
      if (state.busy) return;
      if (!state.files.length) { SP.toast('请先选择文件', 'err'); return; }
      state.busy = true;
      runBtn.disabled = true; runBtn.textContent = '处理中…';
      prog.classList.add('on');
      resultPanel.classList.add('hidden');
      const setProgress = (p, text) => {
        prog.querySelector('i').style.width = Math.round(Math.max(0, Math.min(1, p)) * 100) + '%';
        if (text) stat.textContent = text;
      };
      setProgress(0.02, '准备中…');
      try {
        const ctx = { files: state.files, opts, onProgress: setProgress, tool };
        const result = await tool.run(ctx);
        setProgress(1, result.note || '完成');
        showResult(result, tool);
      } catch (e) {
        console.error(e);
        SP.toast('处理失败：' + e.message, 'err');
        stat.textContent = '失败：' + e.message;
      } finally {
        state.busy = false;
        runBtn.disabled = false; runBtn.textContent = '开始处理';
      }
    });

    /* 结果 */
    function showResult(result, tool) {
      resultPanel.innerHTML = '';
      resultPanel.classList.remove('hidden');
      const files = (result.files || []).slice();
      if (result.extra) result.extra.forEach(f => { if (!files.find(x => x.name === f.name)) files.push(f); });
      resultPanel.appendChild(SP.el('h3', { text: '✔ 处理完成' }));
      resultPanel.appendChild(SP.el('p', { text: (result.note || '') + ' · 共 ' + files.length + ' 个文件 · 全部在本地完成，未上传。' }));
      const list = SP.el('div', { class: 'dl-list' });
      files.forEach(f => {
        const item = SP.el('div', { class: 'dl-item' });
        item.appendChild(SP.el('div', { class: 'dl-name', text: f.name }));
        item.appendChild(SP.el('div', { class: 'dl-size', text: SP.fmtSize(f.blob ? f.blob.size : 0) }));
        const a = SP.el('a', { href: '#', text: '下载' });
        a.addEventListener('click', ev => { ev.preventDefault(); SP.download(f.blob, f.name); });
        item.appendChild(a);
        list.appendChild(item);
      });
      resultPanel.appendChild(list);
      const row = SP.el('div', { class: 'actions' });
      const dlAll = SP.el('button', { class: 'btn primary', text: files.length > 1 ? '全部下载 (ZIP)' : '下载文件' });
      dlAll.addEventListener('click', () => SP.downloadAll(files, SP.stripExt(state.files[0] ? state.files[0].name : 'output') + '-localpdf.zip'));
      row.appendChild(dlAll);
      const again = SP.el('button', { class: 'btn ghost', text: '处理新文件' });
      again.addEventListener('click', () => {
        state.files = []; resultPanel.classList.add('hidden'); optPanel.classList.add('hidden');
        uploadPanel.classList.remove('hidden'); benchHost.classList.add('hidden'); customHost.classList.add('hidden');
        drawFiles(); window.scrollTo({ top: 0, behavior: 'smooth' });
      });
      row.appendChild(again);
      resultPanel.appendChild(row);
      window.scrollTo({ top: 0, behavior: 'smooth' });
    }

    /* ---------- 工作台 ---------- */
    async function mountBench() {
      if (!state.files.length) return;
      uploadPanel.classList.add('hidden');
      optPanel.classList.add('hidden');
      benchHost.classList.remove('hidden');
      const file = state.files[0];
      try {
        const bytes = await SP.readArrayBuffer(file);
        benchHost.innerHTML = '';
        await SP.Editor.mount(benchHost, {
          bytes,
          filename: file.name,
          mode: tool.mode || 'organize',
          onDone: files => showResult({ files, note: '已在工作台完成编辑' }, tool),
        });
      } catch (e) {
        console.error(e);
        benchHost.innerHTML = '';
        benchHost.appendChild(SP.el('div', { class: 'panel', html: '<h3>无法打开</h3><p class="hint">' + SP.escapeHtml(e.message) + '</p>' }));
      }
    }

    /* ---------- 阅读器 ---------- */
    async function mountReader() {
      if (!state.files.length) return;
      uploadPanel.classList.add('hidden');
      optPanel.classList.add('hidden');
      customHost.classList.remove('hidden');
      customHost.innerHTML = '';
      const file = state.files[0];
      const bytes = await SP.readArrayBuffer(file);
      const pdf = await SP.openPdf(bytes);
      let scale = 1.3;

      const bar = SP.el('div', { class: 'panel' });
      const zoomOut = SP.el('button', { class: 'btn ghost sm', text: '－' });
      const zoomIn = SP.el('button', { class: 'btn ghost sm', text: '＋' });
      const pageInfo = SP.el('span', { class: 'kbd', text: '共 ' + pdf.numPages + ' 页' });
      const search = SP.el('input', { type: 'text', placeholder: '全文搜索…', style: { padding: '8px 12px', borderRadius: '8px', border: '1px solid var(--line)', flex: '1', maxWidth: '260px' } });
      const found = SP.el('span', { class: 'muted', style: { fontSize: '13px' } });
      bar.appendChild(zoomOut); bar.appendChild(zoomIn); bar.appendChild(pageInfo); bar.appendChild(search); bar.appendChild(found);
      customHost.appendChild(bar);

      const view = SP.el('div', { class: 'canvas-wrap' });
      customHost.appendChild(view);

      async function render() {
        view.innerHTML = '';
        for (let i = 1; i <= pdf.numPages; i++) {
          const { canvas } = await SP.renderPdfPage(pdf, i, { scale });
          const box = SP.el('div', { class: 'pagebox' });
          box.appendChild(canvas);
          box.appendChild(SP.el('div', { class: 'pbadge', text: '第 ' + i + ' 页' }));
          view.appendChild(box);
        }
      }
      zoomIn.addEventListener('click', () => { scale = Math.min(3, scale + 0.25); render(); });
      zoomOut.addEventListener('click', () => { scale = Math.max(0.5, scale - 0.25); render(); });
      search.addEventListener('keydown', async ev => {
        if (ev.key !== 'Enter') return;
        const q = search.value.trim();
        if (!q) return;
        found.textContent = '搜索中…';
        const pages = await SP.extractPdfText(pdf);
        const hits = pages.filter(p => p.text.toLowerCase().includes(q.toLowerCase()));
        found.textContent = hits.length ? '命中 ' + hits.length + ' 页：第 ' + hits.map(h => h.page).join(', ') + ' 页' : '没有找到';
      });
      await render();
    }

    /* ---------- 对话 ---------- */
    async function mountChat() {
      if (!state.files.length) return;
      uploadPanel.classList.add('hidden');
      optPanel.classList.add('hidden');
      customHost.classList.remove('hidden');
      customHost.innerHTML = '';
      const file = state.files[0];
      const bytes = await SP.readArrayBuffer(file);
      const pdf = await SP.openPdf(bytes);
      const pages = await SP.extractPdfText(pdf);
      const text = pages.map(p => p.text).join('\n');

      const info = SP.el('div', { class: 'panel' }, [
        SP.el('h3', { text: '💬 与「' + file.name + '」对话' }),
        SP.el('p', { class: 'hint', text: '已提取 ' + text.length + ' 字。' + (SP.AI.hasLLM() ? '当前使用你配置的大模型（' + (SP.AI.getConfig().model || '') + '）。' : '当前为本地检索模式（无需联网即可用）；在下方可配置 OpenAI 兼容端点以获得生成式回答。') }),
      ]);
      customHost.appendChild(info);

      const cfgPanel = SP.el('div', { class: 'panel' });
      const cfg = SP.AI.getConfig();
      const mkField = (label, val, ph) => {
        const f = SP.el('div', { class: 'field' }, [SP.el('label', { text: label })]);
        const i = SP.el('input', { type: 'text', value: val || '', placeholder: ph || '' });
        f.appendChild(i);
        return { f, i };
      };
      const f1 = mkField('API Base（OpenAI 兼容，例：http://localhost:11434/v1）', cfg.baseUrl, 'http://localhost:11434/v1');
      const f2 = mkField('模型名（例：qwen2.5 / gpt-4o-mini）', cfg.model, 'qwen2.5');
      const f3 = mkField('API Key（可留空）', cfg.apiKey, 'sk-...');
      cfgPanel.appendChild(f1.f); cfgPanel.appendChild(f2.f); cfgPanel.appendChild(f3.f);
      const saveCfg = SP.el('button', { class: 'btn ghost sm', text: '保存 AI 配置' });
      saveCfg.addEventListener('click', () => {
        SP.AI.setConfig({ baseUrl: f1.i.value.trim(), model: f2.i.value.trim(), apiKey: f3.i.value.trim() });
        SP.toast('已保存，将使用 ' + (f2.i.value || '本地算法'));
        route();
      });
      cfgPanel.appendChild(saveCfg);
      cfgPanel.appendChild(SP.el('p', { class: 'hint', text: '支持任何 OpenAI 兼容服务（Ollama / vLLM / LM Studio / DeepSeek / OpenAI）。密钥只存在本机 localStorage。' }));
      customHost.appendChild(cfgPanel);

      const chat = SP.el('div', { class: 'panel' });
      const box = SP.el('div', { class: 'chatbox' });
      chat.appendChild(box);
      const inputRow = SP.el('div', { class: 'actions', style: { marginTop: '12px' } });
      const q = SP.el('input', { type: 'text', placeholder: '问点什么，比如：这份文档的付款条件是什么？', style: { flex: '1', padding: '11px 14px', borderRadius: '8px', border: '1px solid var(--line)' } });
      const send = SP.el('button', { class: 'btn primary', text: '发送' });
      inputRow.appendChild(q); inputRow.appendChild(send);
      chat.appendChild(inputRow);
      customHost.appendChild(chat);

      const history = [];
      const addMsg = (role, txt) => {
        const m = SP.el('div', { class: 'msg ' + role, text: txt });
        box.appendChild(m);
        box.scrollTop = box.scrollHeight;
        return m;
      };
      addMsg('sys', '文档已加载，可以开始提问');
      if (!text.trim()) addMsg('sys', '⚠️ 没有提取到文字，可能是扫描件，请先运行 OCR');

      async function ask() {
        const question = q.value.trim();
        if (!question) return;
        q.value = '';
        addMsg('me', question);
        const thinking = addMsg('ai', '思考中…');
        try {
          let answer;
          if (SP.AI.hasLLM()) {
            answer = await SP.AI.askWithLLM(question, text, history);
          } else {
            answer = SP.AI.answerFromText(question, text).answer;
          }
          thinking.textContent = answer || '（没有回答）';
          history.push({ role: 'user', content: question }, { role: 'assistant', content: answer });
        } catch (e) {
          thinking.textContent = '调用失败：' + e.message + '\n\n可改用本地检索模式（清空上方 Base/模型）后重试。';
        }
        box.scrollTop = box.scrollHeight;
      }
      send.addEventListener('click', ask);
      q.addEventListener('keydown', e => { if (e.key === 'Enter') ask(); });
    }

    /* ---------- 表单填写 ---------- */
    async function mountForm() {
      if (!state.files.length) return;
      uploadPanel.classList.add('hidden');
      optPanel.classList.add('hidden');
      customHost.classList.remove('hidden');
      customHost.innerHTML = '';
      const file = state.files[0];
      const bytes = await SP.readArrayBuffer(file);
      const { doc, error } = await SP.Pdf.tryLoad(bytes);
      if (!doc) {
        customHost.appendChild(SP.el('div', { class: 'panel', text: '无法打开：' + error }));
        return;
      }
      const fields = SP.Pdf.formFields(doc);
      const panel = SP.el('div', { class: 'panel' });
      panel.appendChild(SP.el('h3', { text: '表单字段（共 ' + fields.length + ' 个）' }));
      panel.appendChild(SP.el('p', { class: 'hint', text: '提示：表单字段沿用原 PDF 的内置字体，中文可能显示为空白/方块。需要写中文时请用「编辑 PDF」把文字直接画到页面上。' }));
      if (!fields.length) {
        panel.appendChild(SP.el('p', { class: 'hint', text: '这个 PDF 没有可填写的 AcroForm 字段。可以使用「编辑 PDF」直接把文字写到页面上。' }));
        const go = SP.el('button', { class: 'btn', text: '转到编辑 PDF' });
        go.addEventListener('click', () => location.hash = '#/t/edit-pdf');
        panel.appendChild(go);
        customHost.appendChild(panel);
        return;
      }
      const values = {};
      fields.forEach((f, i) => {
        const fd = SP.el('div', { class: 'field', style: { marginBottom: '10px' } }, [
          SP.el('label', { text: (i + 1) + '. ' + f.name + '  [' + f.type + ']' }),
        ]);
        const inp = SP.el('input', { type: 'text', value: f.value || '', placeholder: f.type === 'CheckBox' ? '填 true/on 勾选' : '' });
        inp.addEventListener('input', () => { values[f.name] = inp.value; });
        fd.appendChild(inp);
        panel.appendChild(fd);
      });
      const row = SP.el('div', { class: 'actions' });
      const fillBtn = SP.el('button', { class: 'btn primary', text: '填写并导出' });
      fillBtn.addEventListener('click', async () => {
        try {
          fillBtn.disabled = true;
          const out = await SP.Pdf.fillForm(doc, values);
          showResult({ files: [{ name: SP.stripExt(file.name) + '-已填写.pdf', blob: new Blob([out], { type: 'application/pdf' }) }] }, tool);
        } catch (e) {
          SP.toast('填写失败：' + e.message, 'err');
        } finally { fillBtn.disabled = false; }
      });
      row.appendChild(fillBtn);
      panel.appendChild(row);
      customHost.appendChild(panel);
    }

    drawFiles();
    if (state.files.length) {
      if (isWorkbench) mountBench();
      else if (isReader) mountReader();
      else if (isChat) mountChat();
      else if (isForm) mountForm();
    }
    window.scrollTo({ top: 0 });
  }

  /* ---------------- 分类页 ---------------- */
  function renderCat(catId) {
    const cat = SP.T.CATS.find(c => c.id === catId);
    if (!cat) { location.hash = '#/'; return; }
    document.title = cat.name + ' — 本地 PDF 工具箱';
    app.innerHTML = '';
    const sec = SP.el('section', { class: 'section', style: { paddingTop: '36px' } });
    sec.appendChild(SP.el('div', { class: 'section-head' }, [
      SP.el('div', {}, [SP.el('h2', { text: cat.name }), SP.el('p', { text: cat.desc })]),
    ]));
    const grid = SP.el('div', { class: 'grid' });
    SP.T.byCat(catId).forEach(t => {
      const card = SP.el('button', { class: 'card', onclick: () => location.hash = '#/t/' + t.id });
      card.appendChild(SP.el('div', { class: 'ico', text: t.icon || '📄' }));
      card.appendChild(SP.el('h4', { text: t.name }));
      card.appendChild(SP.el('p', { text: t.desc }));
      card.appendChild(SP.el('span', { class: 'tag free', text: '浏览器内处理' }));
      grid.appendChild(card);
    });
    sec.appendChild(grid);
    app.appendChild(sec);
  }

  /* ---------------- 路由 ---------------- */
  function route() {
    const hash = location.hash.replace(/^#\/?/, '');
    const parts = hash.split('/').filter(Boolean);
    SP.$$('.nav a').forEach(a => a.classList.remove('active'));
    if (!parts.length) {
      renderHome();
      return;
    }
    if (parts[0] === 'cat' && parts[1]) {
      renderCat(parts[1]);
      const nav = SP.$('.nav a[data-nav="' + parts[1] + '"]');
      if (nav) nav.classList.add('active');
      return;
    }
    if (parts[0] === 't' && parts[1]) {
      const tool = SP.T.byId(parts[1]);
      if (!tool) { location.hash = '#/'; return; }
      renderTool(tool);
      const nav = SP.$('.nav a[data-nav="' + tool.cat + '"]');
      if (nav) nav.classList.add('active');
      return;
    }
    renderHome();
  }

  window.addEventListener('hashchange', route);
  route();

  // 快捷键：/ 聚焦搜索
  window.addEventListener('keydown', e => {
    if (e.key === '/' && !/input|textarea|select/i.test(document.activeElement.tagName)) {
      const s = document.getElementById('toolSearch');
      if (s) { e.preventDefault(); s.focus(); }
    }
  });
})(window.SP);
