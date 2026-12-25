/* ============================================================
   ai.js — AI 能力（本地 TextRank 摘要 / 检索问答 / 翻译 / 出题）
   可选接入任意 OpenAI 兼容端点（含本地 Ollama）；未配置时使用本地摘要与检索。
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';
  const AI = {};

  const KEY = 'sp_ai_cfg_v1';
  AI.getConfig = function () {
    try { return JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) { return {}; }
  };
  AI.setConfig = function (cfg) {
    localStorage.setItem(KEY, JSON.stringify(cfg || {}));
  };
  AI.hasLLM = function () {
    const c = AI.getConfig();
    return !!(c.baseUrl && c.model);
  };

  /* ---------------- 分词 / 句子 ---------------- */
  const STOP = new Set(('的 了 和 是 在 我 有 就 不 人 都 一 一个 上 也 很 到 说 要 去 你 会 着 没有 看 好 自己 这 那 与 及 或 而 但 为 以 于 从 被 把 让 对 中 等 之 其 此 该 并 可 将 我们 他们 这个 那个 什么 如果 因为 所以 但是 还是 已经 以及 通过 进行 可以 需要 使用 提供 支持 包括 目前 相关 内容 问题 方法 方式 时间 情况 工作 系统 数据 文件 页面').split(/\s+/));
  const STOP_EN = new Set(('the a an and or of to in for on with is are was were be been it this that as at by from we you they he she i not no but if then than so such can will would should could may might have has had do does did more most other some any all each which who whom whose what when where why how').split(/\s+/));

  AI.tokenize = function (text) {
    const out = [];
    // 中文连续串 -> 2-gram 滑窗（保证“付款条件”这类跨词边界也能命中）
    const cjk = /[\u4e00-\u9fff]+/g;
    let m;
    while ((m = cjk.exec(text))) {
      const s = m[0];
      if (s.length === 1) { if (!STOP.has(s)) out.push(s); continue; }
      for (let i = 0; i < s.length - 1; i++) {
        const g = s.slice(i, i + 2);
        if (!STOP.has(g)) out.push(g);
      }
    }
    // 英文/数字词
    const en = /[A-Za-z][A-Za-z0-9\-']+/g;
    while ((m = en.exec(text))) {
      const w = m[0].toLowerCase();
      if (!STOP_EN.has(w) && w.length > 1) out.push(w);
    }
    return out;
  };

  AI.splitSentences = function (text) {
    const clean = String(text).replace(/\r/g, '');
    const parts = clean.split(/(?<=[。！？!?\.\;；])\s*|\n+/).map(s => s.trim()).filter(s => s.length > 8);
    return parts.length ? parts : clean.split(/\n+/).filter(Boolean);
  };

  /* ---------------- TextRank 摘要 ---------------- */
  AI.summarize = function (text, opts) {
    opts = opts || {};
    const k = opts.sentences || 5;
    const sents = AI.splitSentences(text);
    if (sents.length <= k) return sents;
    const toks = sents.map(s => new Set(AI.tokenize(s)));
    const n = sents.length;
    const sim = Array.from({ length: n }, () => new Float64Array(n));
    for (let i = 0; i < n; i++) {
      for (let j = i + 1; j < n; j++) {
        let inter = 0;
        toks[i].forEach(w => { if (toks[j].has(w)) inter++; });
        const denom = Math.log(toks[i].size + 1) + Math.log(toks[j].size + 1);
        const v = denom > 0 ? inter / denom : 0;
        sim[i][j] = v; sim[j][i] = v;
      }
    }
    let score = new Float64Array(n).fill(1 / n);
    const d = 0.85;
    for (let it = 0; it < 40; it++) {
      const next = new Float64Array(n);
      for (let i = 0; i < n; i++) {
        let sum = 0;
        for (let j = 0; j < n; j++) {
          if (i === j) continue;
          let outSum = 0;
          for (let k2 = 0; k2 < n; k2++) outSum += sim[j][k2];
          if (outSum > 0) sum += sim[j][i] / outSum * score[j];
        }
        next[i] = (1 - d) + d * sum;
      }
      score = next;
    }
    return sents
      .map((s, i) => ({ s, i, score: score[i] }))
      .sort((a, b) => b.score - a.score)
      .slice(0, k)
      .sort((a, b) => a.i - b.i)
      .map(x => x.s);
  };

  /* ---------------- 关键词 ---------------- */
  AI.keywords = function (text, k) {
    k = k || 12;
    const tf = new Map();
    AI.tokenize(text).forEach(w => tf.set(w, (tf.get(w) || 0) + 1));
    const total = Array.from(tf.values()).reduce((a, b) => a + b, 0) || 1;
    return Array.from(tf.entries())
      .filter(([w, c]) => c > 1 && w.length > 1)
      .map(([w, c]) => ({ word: w, weight: c / total, count: c }))
      .sort((a, b) => b.weight - a.weight)
      .slice(0, k);
  };

  /* ---------------- 检索式问答（离线可用） ---------------- */
  AI.answerFromText = function (question, text) {
    const qs = new Set(AI.tokenize(question));
    const sents = AI.splitSentences(text);
    if (!sents.length) return { answer: '文档中没有可检索的文本（可能是扫描件，请先做 OCR）。', hits: [] };
    const scored = sents.map((s, i) => {
      const st = new Set(AI.tokenize(s));
      let overlap = 0;
      qs.forEach(w => { if (st.has(w)) overlap += 1; });
      // 长句惩罚 + 位置偏好
      const score = overlap / Math.sqrt(st.size + 1) + (overlap ? 0.15 : 0) - i * 0.0002;
      return { s, i, score, overlap };
    }).filter(x => x.overlap > 0).sort((a, b) => b.score - a.score);

    if (!scored.length) {
      return { answer: '在文档中没有找到与问题直接相关的句子。可尝试换用文档中的关键词。', hits: [] };
    }
    const top = scored.slice(0, 3);
    return {
      answer: top.map(x => '• ' + x.s).join('\n'),
      hits: top,
    };
  };

  /* ---------------- LLM 调用（OpenAI 兼容） ---------------- */
  AI.chat = async function (messages, opts) {
    const cfg = AI.getConfig();
    if (!cfg.baseUrl || !cfg.model) throw new Error('未配置 AI 端点');
    const url = cfg.baseUrl.replace(/\/+$/, '') + '/chat/completions';
    const res = await fetch(url, {
      method: 'POST',
      headers: Object.assign({ 'Content-Type': 'application/json' },
        cfg.apiKey ? { Authorization: 'Bearer ' + cfg.apiKey } : {}),
      body: JSON.stringify({
        model: cfg.model,
        messages,
        temperature: opts && opts.temperature != null ? opts.temperature : 0.3,
        max_tokens: opts && opts.maxTokens || 1600,
      }),
    });
    if (!res.ok) throw new Error('AI 接口返回 ' + res.status + ' ' + (await res.text()).slice(0, 200));
    const data = await res.json();
    const msg = data.choices && data.choices[0] && (data.choices[0].message || {});
    return msg.content || '';
  };

  AI.askWithLLM = async function (question, context, history) {
    const sys = '你是一个 PDF 文档问答助手。只依据用户提供的文档内容回答，回答简洁准确，使用中文。若文档中没有答案，明确说明。';
    const messages = [{ role: 'system', content: sys }];
    (history || []).slice(-8).forEach(m => messages.push({ role: m.role, content: m.content }));
    messages.push({ role: 'user', content: '文档内容：\n' + String(context).slice(0, 24000) + '\n\n问题：' + question });
    return AI.chat(messages);
  };

  AI.summarizeWithLLM = async function (text, lang) {
    const messages = [
      { role: 'system', content: '你是专业文档摘要助手，输出中文要点列表。' },
      { role: 'user', content: '请用' + (lang || '中文') + '总结以下文档，给出 6 条以内要点与一句话结论：\n\n' + String(text).slice(0, 24000) },
    ];
    return AI.chat(messages, { temperature: 0.2 });
  };

  /* ---------------- 翻译 ---------------- */
  AI.translate = async function (text, target, source) {
    // 1) 已配置 LLM：直接翻译
    if (AI.hasLLM()) {
      const messages = [
        { role: 'system', content: '你是专业翻译。只输出译文，不要解释。保持段落与列表结构。' },
        { role: 'user', content: `把下面的内容翻译成${target || '英文'}${source ? '（源语言：' + source + '）' : ''}：\n\n` + String(text).slice(0, 20000) },
      ];
      return { text: await AI.chat(messages, { temperature: 0.1 }), engine: 'LLM' };
    }
    // 2) 浏览器内置 Translator API（Chrome 138+）
    if (window.Translator && typeof window.Translator.create === 'function') {
      try {
        const pair = { sourceLanguage: source || 'en', targetLanguage: target === '中文' ? 'zh' : (target || 'en') };
        const avail = await window.Translator.availability(pair);
        if (avail !== 'unavailable') {
          const tr = await window.Translator.create(pair);
          const out = await tr.translate(String(text));
          return { text: out, engine: '浏览器内置 Translator' };
        }
      } catch (e) { /* 继续降级 */ }
    }
    // 3) 离线词典（常见词级替换，说明局限）
    return {
      text: AI.fallbackTranslate(text, target),
      engine: '本地词典（仅术语级替换，建议配置 AI 端点获得高质量译文）',
    };
  };

  const DICT_EN_ZH = {
    the: '', of: '的', and: '和', to: '到', in: '在', is: '是', are: '是', for: '为', on: '在', with: '与',
    document: '文档', file: '文件', page: '页面', pages: '页面', pdf: 'PDF', summary: '摘要', report: '报告',
    contract: '合同', invoice: '发票', total: '合计', date: '日期', name: '名称', address: '地址', email: '邮箱',
    phone: '电话', company: '公司', customer: '客户', signature: '签名', password: '密码', image: '图片',
    text: '文本', number: '编号', amount: '金额', price: '价格', tax: '税', payment: '付款', order: '订单',
    version: '版本', created: '创建', updated: '更新', author: '作者', title: '标题', content: '内容',
    requirement: '需求', project: '项目', team: '团队', user: '用户', data: '数据', system: '系统',
    service: '服务', product: '产品', support: '支持',使用: 'use', please: '请', thanks: '谢谢',
  };
  AI.fallbackTranslate = function (text, target) {
    let s = String(text);
    Object.keys(DICT_EN_ZH).forEach(k => {
      const re = new RegExp('\\b' + k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b', 'gi');
      s = s.replace(re, DICT_EN_ZH[k]);
    });
    return s;
  };

  /* ---------------- 出题（本地生成） ---------------- */
  AI.generateQuiz = function (text, count) {
    count = count || 5;
    const sents = AI.splitSentences(text).filter(s => s.length > 12);
    // 候选答案：出现过的中文 2-4 字片段 / 英文词，按频次排序
    const freq = new Map();
    AI.tokenize(text).forEach(w => freq.set(w, (freq.get(w) || 0) + 1));
    const cands = Array.from(freq.entries())
      .filter(([w]) => w.length >= 2)
      .sort((a, b) => b[1] - a[1])
      .map(([w]) => w);
    const items = [];
    const used = new Set();
    for (const s of sents) {
      if (items.length >= count) break;
      let answer = null, pos = -1;
      for (const w of cands) {
        const p = s.indexOf(w);
        if (p > 0 && s.length - p > w.length) { answer = w; pos = p; break; }
      }
      if (!answer) {
        // 退化为“挖掉句中一段连续汉字”
        const m = s.match(/[\u4e00-\u9fff]{2,4}/);
        if (!m || s.indexOf(m[0]) <= 0) continue;
        answer = m[0]; pos = s.indexOf(m[0]);
      }
      if (!answer || used.has(answer)) continue;
      used.add(answer);
      const blanked = s.slice(0, pos) + '＿＿＿＿' + s.slice(pos + answer.length);
      const distractors = cands.filter(w => w !== answer && !blanked.includes(w)).slice(0, 3);
      while (distractors.length < 3) distractors.push(['选项甲', '选项乙', '选项丙'][distractors.length]);
      const options = [answer, ...distractors].sort(() => Math.random() - 0.5);
      items.push({
        type: 'choice',
        question: '填空：' + blanked,
        options,
        answer,
        explanation: '原文：' + s,
      });
    }
    return items;
  };

  SP.AI = AI;
})(window.SP);
