/* ============================================================
   office.js — Office 文档生成与解析（docx / xlsx / pptx / pdf）
   全部在浏览器内用 JSZip 手写 OOXML，或解析 OOXML。
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';

  const Office = {};
  const esc = s => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
    // 去掉 XML 1.0 非法控制字符
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');

  const xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  /* ==========================================================
     1. 生成 DOCX
     ========================================================== */
  /** blocks: [{text, style:'h1'|'h2'|'p'|'li', bold, italic, size, align, pageBreak}] */
  Office.docx = async function (blocks, opts) {
    opts = opts || {};
    const title = opts.title || 'Document';
    const paras = [];
    for (const b of blocks) {
      const style = b.style || 'p';
      const size = b.size || (style === 'h1' ? 36 : style === 'h2' ? 28 : 22);
      const align = b.align || (style === 'h1' || style === 'h2' ? 'center' : 'left');
      const jc = { left: 'left', center: 'center', right: 'right', justify: 'both' }[align] || 'left';
      const indent = b.indent
        ? `<w:ind w:left="${b.indent}"/>`
        : (style === 'li' ? '<w:ind w:left="360" w:hanging="180"/>' : '');
      const keepLines = b.keepLines ? '<w:keepLines/>' : '';
      const bold = b.bold || style === 'h1' || style === 'h2' ? '<w:b/>' : '';
      const spacing = style === 'h1' ? '<w:spacing w:before="240" w:after="120"/>' : style === 'h2' ? '<w:spacing w:before="200" w:after="80"/>' : '<w:spacing w:after="60"/>';
      const runs = String(b.text == null ? '' : b.text).split('\n').map((line, idx) =>
        (idx ? '<w:r><w:br/></w:r>' : '') +
        `<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/>${bold}<w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr><w:t xml:space="preserve">${esc(line)}</w:t></w:r>`
      ).join('');
      const brk = b.pageBreak ? '<w:r><w:br w:type="page"/></w:r>' : '';
      paras.push(`<w:p><w:pPr>${keepLines}${spacing}<w:jc w:val="${jc}"/>${indent}</w:pPr>${brk}${runs}</w:p>`);
    }
    if (!paras.length) paras.push('<w:p/>');

    const documentXml = xmlHead +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' + paras.join('') +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>' +
      '</w:body></w:document>';

    const contentTypes = xmlHead +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>';

    const rels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '</Relationships>';

    const docRels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>';

    const styles = xmlHead +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>' +
      '<w:pPrDefault><w:pPr><w:spacing w:after="60" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      '</w:styles>';

    const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    const core = xmlHead +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<dc:title>${esc(title)}</dc:title><dc:creator>Local PDF Toolbox</dc:creator>` +
      `<cp:lastModifiedBy>Local PDF Toolbox</cp:lastModifiedBy>` +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>` +
      `<dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>` +
      '</cp:coreProperties>';

    const app = xmlHead +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>Local PDF Toolbox</Application></Properties>';

    const zip = new JSZip();
    zip.file('[Content_Types].xml', contentTypes);
    zip.file('_rels/.rels', rels);
    zip.file('word/document.xml', documentXml);
    zip.file('word/styles.xml', styles);
    zip.file('word/_rels/document.xml.rels', docRels);
    zip.file('docProps/core.xml', core);
    zip.file('docProps/app.xml', app);
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  };

  /** PDF 行文本 -> DOCX（保留左缩进与字号，版面更接近原文档） */
  Office.pdfPagesToDocx = async function (pages, opts) {
    opts = opts || {};
    const blocks = [];
    if (opts.title) blocks.push({ text: opts.title, style: 'h1' });
    pages.forEach((p, i) => {
      if (opts.keepPageLabels !== false && pages.length > 1) {
        blocks.push({ text: '第 ' + p.page + ' 页', style: 'h2', pageBreak: i > 0 });
      }
      const rows = p.rows || (p.lines || []).map(t => ({ text: t, x: 0, size: 10 }));
      // 以本页最小 x 作为左边距基准
      let minX = Infinity;
      rows.forEach(r => { if (r.text.trim() && r.x < minX) minX = r.x; });
      if (!isFinite(minX)) minX = 0;
      const baseSize = rows.length ? Math.min.apply(null, rows.map(r => r.size || 10)) : 10;
      rows.forEach(r => {
        const trimmed = r.text.trim();
        if (!trimmed) { blocks.push({ text: ' ', style: 'p' }); return; }
        const indentTwips = Math.max(0, Math.round((r.x - minX) * 20)); // 1pt = 20 twips
        const halfPts = Math.max(2, Math.min(200, Math.round((r.size || baseSize) * 2)));
        blocks.push({
          text: r.text,
          style: 'p',
          size: halfPts,
          indent: indentTwips,
          keepLines: true,
        });
      });
    });
    return Office.docx(blocks, { title: opts.title });
  };

  /* ==========================================================
     2. 生成 XLSX
     ========================================================== */
  /** sheets: [{name, rows:[[cell,...]]}] */
  Office.xlsx = async function (sheets, opts) {
    opts = opts || {};
    const colName = n => {
      let s = '';
      n = n + 1;
      while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
      return s;
    };
    const sheetXml = rows => {
      const maxCols = Math.max(1, ...rows.map(r => r.length));
      const cols = Array.from({ length: maxCols }, (_, i) =>
        `<col min="${i + 1}" max="${i + 1}" width="${Math.min(60, Math.max(10, 12))}" customWidth="1"/>`).join('');
      const body = rows.map((row, ri) =>
        `<row r="${ri + 1}">` + row.map((cell, ci) => {
          const ref = colName(ci) + (ri + 1);
          if (cell == null || cell === '') return `<c r="${ref}"/>`;
          if (typeof cell === 'number' && isFinite(cell)) return `<c r="${ref}"><v>${cell}</v></c>`;
          return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(cell)}</t></is></c>`;
        }).join('') + '</row>').join('');
      return xmlHead +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `<cols>${cols}</cols><sheetData>${body}</sheetData></worksheet>`;
    };

    const n = sheets.length;
    const contentTypes = xmlHead +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
      '</Types>';

    const rels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const workbook = xmlHead +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
      sheets.map((s, i) => `<sheet name="${esc((s.name || ('Sheet' + (i + 1))).slice(0, 31).replace(/[\\\/\?\*\[\]:]/g, '_'))}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
      '</sheets></workbook>';

    const wbRels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
      '</Relationships>';

    const zip = new JSZip();
    zip.file('[Content_Types].xml', contentTypes);
    zip.file('_rels/.rels', rels);
    zip.file('xl/workbook.xml', workbook);
    zip.file('xl/_rels/workbook.xml.rels', wbRels);
    sheets.forEach((s, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s.rows)));
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  };

  /** PDF 文本行 -> XLSX（按 x 坐标聚类成列，列位置更接近原版面） */
  Office.pdfPagesToXlsx = function (pages, opts) {
    opts = opts || {};
    const sheets = pages.map(p => {
      const rows = (p.rows || []).filter(r => r.text.trim());
      if (!rows.length) return { name: '第' + p.page + '页', rows: [['']] };
      // 1) 收集所有 x 起点并聚类（阈值 10pt）
      const xs = rows.map(r => r.x).sort((a, b) => a - b);
      const cols = [];
      for (const x of xs) {
        if (!cols.length || x - cols[cols.length - 1] > 10) cols.push(x);
      }
      // 2) 每行按最近的列首归位
      const grid = rows.map(r => {
        const cells = new Array(cols.length).fill('');
        let idx = 0, best = Infinity;
        cols.forEach((cx, i) => { const d = Math.abs(cx - r.x); if (d < best) { best = d; idx = i; } });
        cells[idx] = r.text.trim();
        return cells;
      });
      return { name: '第' + p.page + '页', rows: grid.length ? grid : [['']] };
    });
    return Office.xlsx(sheets.length ? sheets : [{ name: 'Sheet1', rows: [['无文本']] }]);
  };

  /* ==========================================================
     3. 生成 PPTX
     ========================================================== */
  const THEME = xmlHead +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">' +
    '<a:themeElements>' +
    '<a:clrScheme name="Office">' +
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="FF4B3E"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
    '</a:clrScheme>' +
    '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:majorFont>' +
    '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
    '<a:fmtScheme name="Office">' +
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
    '<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' +
    '<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements></a:theme>';

  /**
   * slides: [{title, lines:[], image?:{bytes, mime, w, h}}]
   * 16:9 (12192000 x 6858000 EMU)
   */
  Office.pptx = async function (slides, opts) {
    opts = opts || {};
    const EMU_W = 12192000, EMU_H = 6858000;
    const zip = new JSZip();
    const n = slides.length;

    const contentTypes = xmlHead +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('') +
      '</Types>';

    const rels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
      '</Relationships>';

    const presentation = xmlHead +
      '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
      '<p:sldIdLst>' +
      slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('') +
      '</p:sldIdLst>' +
      `<p:sldSz cx="${EMU_W}" cy="${EMU_H}"/><p:notesSz cx="6858000" cy="9144000"/>` +
      '</p:presentation>';

    const presRels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>' +
      slides.map((_, i) => `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join('') +
      '</Relationships>';

    const master = xmlHead +
      '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:cSld><p:spTree>' +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      '</p:spTree></p:cSld>' +
      '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" ' +
      'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
      '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
      '</p:sldMaster>';

    const masterRels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>' +
      '</Relationships>';

    const layout = xmlHead +
      '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">' +
      '<p:cSld name="Blank"><p:spTree>' +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      '</p:spTree></p:cSld>' +
      '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';

    const layoutRels = xmlHead +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
      '</Relationships>';

    zip.file('[Content_Types].xml', contentTypes);
    zip.file('_rels/.rels', rels);
    zip.file('ppt/presentation.xml', presentation);
    zip.file('ppt/_rels/presentation.xml.rels', presRels);
    zip.file('ppt/slideMasters/slideMaster1.xml', master);
    zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', masterRels);
    zip.file('ppt/slideLayouts/slideLayout1.xml', layout);
    zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', layoutRels);
    zip.file('ppt/theme/theme1.xml', THEME);

    for (let i = 0; i < n; i++) {
      const s = slides[i];
      const shapes = [];
      let shapeId = 2;
      if (s.title) {
        shapes.push(
          '<p:sp><p:nvSpPr><p:cNvPr id="' + (shapeId++) + '" name="Title"/>' +
          '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr>' +
          '<p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="11277600" cy="1035048"/></a:xfrm>' +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
          '<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>' +
          '<a:p><a:r><a:rPr lang="zh-CN" sz="3200" b="1" dirty="0"><a:solidFill><a:srgbClr val="16181D"/></a:solidFill><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr>' +
          '<a:t>' + esc(s.title) + '</a:t></a:r></a:p></p:txBody></p:sp>'
        );
      }
      if (s.lines && s.lines.length) {
        const body = s.lines.slice(0, 12).map(line =>
          '<a:p><a:r><a:rPr lang="zh-CN" sz="1400" dirty="0"><a:solidFill><a:srgbClr val="333333"/></a:solidFill>' +
          '<a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>' + esc(line) + '</a:t></a:r></a:p>'
        ).join('');
        const y = s.image ? 3200000 : 1500000;
        const h = s.image ? 3200000 : 4800000;
        shapes.push(
          '<p:sp><p:nvSpPr><p:cNvPr id="' + (shapeId++) + '" name="Body"/>' +
          '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr/></p:nvSpPr>' +
          '<p:spPr><a:xfrm><a:off x="457200" y="' + y + '"/><a:ext cx="11277600" cy="' + h + '"/></a:xfrm>' +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
          '<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>' + body + '</p:txBody></p:sp>'
        );
      }
      if (s.image) {
        const mediaName = `image${i + 1}.${s.image.ext || 'png'}`;
        zip.file('ppt/media/' + mediaName, s.image.bytes);
        // 图片按 16:9 内容区居中缩放
        const maxW = 10972800, maxH = 4800000, offX = 457200, offY = 1400000;
        const ratio = s.image.w / s.image.h;
        let w = maxW, h = w / ratio;
        if (h > maxH) { h = maxH; w = h * ratio; }
        const x = offX + (maxW - w) / 2, y = offY + (maxH - h) / 2;
        shapes.push(
          '<p:pic><p:nvPicPr><p:cNvPr id="' + (shapeId++) + '" name="Picture ' + (i + 1) + '"/>' +
          '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
          '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
          '<p:spPr><a:xfrm><a:off x="' + Math.round(x) + '" y="' + Math.round(y) + '"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm>' +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        );
      }
      const slideXml = xmlHead +
        '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
        '<p:cSld><p:spTree>' +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
        shapes.join('') +
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
      zip.file(`ppt/slides/slide${i + 1}.xml`, slideXml);
      const slideRels = xmlHead +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        (s.image ? `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${s.image.ext === 'jpeg' ? 'image' : 'image'}${i + 1}.${s.image.ext || 'png'}"/>` : '') +
        '</Relationships>';
      zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, slideRels);
    }

    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  };

  /* ==========================================================
     4. 解析：DOCX / XLSX / PPTX / ODT / EPUB -> 块
     ========================================================== */
  Office.parseDocx = async function (file) {
    const arrayBuffer = await SP.readArrayBuffer(file);
    const result = await window.mammoth.convertToHtml({ arrayBuffer }, { styleMap: [] });
    const html = result.value || '';
    const doc = new DOMParser().parseFromString('<div>' + html + '</div>', 'text/html');
    const blocks = [];
    const walk = node => {
      node.childNodes.forEach(ch => {
        if (ch.nodeType !== 1) {
          if (ch.nodeType === 3 && ch.textContent.trim()) blocks.push({ text: ch.textContent.trim(), style: 'p' });
          return;
        }
        const tag = ch.tagName.toLowerCase();
        if (/^h[1-6]$/.test(tag)) blocks.push({ text: ch.textContent.trim(), style: tag === 'h1' ? 'h1' : 'h2' });
        else if (tag === 'p') blocks.push({ text: ch.textContent.trim(), style: 'p' });
        else if (tag === 'li') blocks.push({ text: '• ' + ch.textContent.trim(), style: 'li' });
        else if (tag === 'table') {
          const rows = Array.from(ch.querySelectorAll('tr')).map(tr =>
            Array.from(tr.children).map(td => td.textContent.trim()));
          if (rows.length) blocks.push({ table: rows });
        } else if (tag === 'ul' || tag === 'ol' || tag === 'div') walk(ch);
        else {
          const t = ch.textContent.trim();
          if (t) blocks.push({ text: t, style: 'p' });
        }
      });
    };
    walk(doc.body.firstChild);
    return blocks.filter(b => (b.table && b.table.length) || (b.text && b.text.length));
  };

  Office.parseXlsx = async function (file) {
    const wb = window.XLSX.read(new Uint8Array(await SP.readArrayBuffer(file)), { type: 'array' });
    const sheets = wb.SheetNames.map(name => ({
      name,
      rows: window.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, blankrows: false, defval: '' }),
    }));
    return sheets;
  };

  Office.parsePptx = async function (file) {
    const zip = await JSZip.loadAsync(await SP.readArrayBuffer(file));
    const names = Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n))
      .sort((a, b) => parseInt(a.match(/\d+/)[0]) - parseInt(b.match(/\d+/)[0]));
    const slides = [];
    for (const name of names) {
      const xml = await zip.file(name).async('string');
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const texts = Array.from(doc.getElementsByTagNameNS('*', 't')).map(t => t.textContent.trim()).filter(Boolean);
      slides.push({ title: texts[0] || '', lines: texts.slice(1) });
    }
    return slides;
  };

  Office.parseOdf = async function (file) {
    const zip = await JSZip.loadAsync(await SP.readArrayBuffer(file));
    const f = zip.file('content.xml');
    if (!f) throw new Error('不是有效的 OpenDocument 文件');
    const xml = await f.async('string');
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const paras = Array.from(doc.getElementsByTagNameNS('*', 'p'))
      .map(p => p.textContent.replace(/\s+/g, ' ').trim()).filter(Boolean);
    return paras.map(t => ({ text: t, style: 'p' }));
  };

  Office.parseEpub = async function (file) {
    const zip = await JSZip.loadAsync(await SP.readArrayBuffer(file));
    const htmlFiles = Object.keys(zip.files).filter(n => /\.(x?html|htm)$/i.test(n)).sort();
    const blocks = [];
    for (const name of htmlFiles) {
      const text = await zip.file(name).async('string');
      const doc = new DOMParser().parseFromString(text, 'text/html');
      doc.querySelectorAll('h1,h2,h3,p,li').forEach(el => {
        const t = el.textContent.replace(/\s+/g, ' ').trim();
        if (!t) return;
        const tag = el.tagName.toLowerCase();
        blocks.push({ text: t, style: tag.startsWith('h') ? (tag === 'h1' ? 'h1' : 'h2') : tag === 'li' ? 'li' : 'p' });
      });
    }
    return blocks;
  };

  /* ==========================================================
     5. 排版引擎：blocks -> PDF（Canvas 排版，中文可靠）
     ========================================================== */
  const A4 = { w: 595.28, h: 841.89 };
  const PT = 1;            // 逻辑单位 = pt
  const CSS_PX_TO_PT = 0.75;

  /* ---------- 5.1 Excel 真实网格渲染（保留列宽/行高/合并/格式） ---------- */
  function sheetLayout(ws, opts) {
    const range = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    const cols = [];
    const rows = [];
    const colCount = range.e.c - range.s.c + 1;
    const rowCount = range.e.r - range.s.r + 1;

    // 列宽：Excel 的 wch -> 像素 -> pt
    let totalW = 0;
    for (let c = 0; c < colCount; c++) {
      const info = (ws['!cols'] || [])[range.s.c + c];
      const wch = info && info.wch ? info.wch : (info && info.width ? info.width : 8.43);
      const wPt = (Math.round(wch * 7) + 5) * CSS_PX_TO_PT;
      cols.push({ w: wPt, x: totalW });
      totalW += wPt;
    }
    // 行高：hpt(pt) 默认 14.5
    let totalH = 0;
    for (let r = 0; r < rowCount; r++) {
      const info = (ws['!rows'] || [])[range.s.r + r];
      const h = info && info.hpt ? info.hpt : 14.5;
      rows.push({ h, y: totalH });
      totalH += h;
    }
    // 合并单元格
    const mergeStart = new Map();
    const covered = new Set();
    (ws['!merges'] || []).forEach(m => {
      const r0 = m.s.r - range.s.r, c0 = m.s.c - range.s.c;
      const r1 = m.e.r - range.s.r, c1 = m.e.c - range.s.c;
      if (r0 < 0 || c0 < 0 || r1 >= rowCount || c1 >= colCount) return;
      mergeStart.set(r0 + ',' + c0, { r1, c1 });
      for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
        if (r === r0 && c === c0) continue;
        covered.add(r + ',' + c);
      }
    });
    const cellText = (r, c) => {
      const cell = ws[XLSX.utils.encode_cell({ r: range.s.r + r, c: range.s.c + c })];
      if (!cell) return { text: '', num: false };
      let v = cell.w != null ? cell.w : (cell.v != null ? String(cell.v) : '');
      return { text: String(v), num: cell.t === 'n', bold: !!(cell.s && cell.s.font && cell.s.font.bold) };
    };
    return { cols, rows, totalW, totalH, mergeStart, covered, cellText, colCount, rowCount };
  }

  function wrapTextLines(ctx, text, maxW) {
    if (!text) return [];
    const out = [];
    const tokens = String(text).match(/[\u4e00-\u9fff\u3000-\u303f]|[A-Za-z0-9_@.\-\/%]+|\S|\s+/g) || [text];
    let line = '';
    for (const tk of tokens) {
      const test = line + tk;
      if (ctx.measureText(test).width > maxW && line) {
        out.push(line);
        line = tk.trim() === '' ? '' : tk;
      } else line = test;
    }
    if (line) out.push(line);
    return out;
  }

  /** 把工作表按真实网格画成多页 PDF */
  Office.xlsxToPdf = async function (file, opts) {
    opts = opts || {};
    const buf = await SP.readArrayBuffer(file);
    const wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellStyles: true, cellNF: true });
    const margin = opts.margin == null ? 28 : opts.margin;
    const fonts = ',"PingFang SC","Microsoft YaHei","Noto Sans SC",Arial,sans-serif';
    const pages = [];

    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) continue;
      const L = sheetLayout(ws, opts);
      const landscape = opts.orientation === 'landscape' ||
        (opts.orientation !== 'portrait' && L.totalW > 620);
      const pageW = landscape ? 841.89 : 595.28;
      const pageH = landscape ? 595.28 : 841.89;
      const contentW = pageW - margin * 2;
      const contentH = pageH - margin * 2;
      const scale = L.totalW > contentW ? contentW / L.totalW : 1;
      const colW = L.cols.map(c => c.w * scale);

      // 依据内容重新计算行高（自动换行时更高）
      const ctx0 = document.createElement('canvas').getContext('2d');
      ctx0.font = '10pt' + fonts;
      const rowHeights = L.rows.map((row, r) => {
        let need = row.h;
        for (let c = 0; c < L.colCount; c++) {
          if (L.covered.has(r + ',' + c)) continue;
          const m = L.mergeStart.get(r + ',' + c);
          const width = m ? colW.slice(c, m.c1 + 1).reduce((a, b) => a + b, 0) : colW[c];
          const { text } = L.cellText(r, c);
          if (!text) continue;
          const lines = wrapTextLines(ctx0, text, Math.max(6, width - 4));
          if (lines.length * 12.6 + 2 > need) need = lines.length * 12.6 + 2;
        }
        return need;
      });

      // 分页
      let pageStart = 0, yAcc = 0;
      const pageRanges = [];
      for (let r = 0; r < L.rowCount; r++) {
        const h = rowHeights[r];
        if (yAcc + h > contentH && r > pageStart) { pageRanges.push([pageStart, r]); pageStart = r; yAcc = 0; }
        yAcc += h;
      }
      if (pageStart < L.rowCount) pageRanges.push([pageStart, L.rowCount]);
      if (!pageRanges.length) pageRanges.push([0, 0]);

      pageRanges.forEach(([r0, r1], pi) => {
        const dpr = 2;
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(pageW * dpr);
        canvas.height = Math.round(pageH * dpr);
        const ctx = canvas.getContext('2d');
        ctx.scale(dpr, dpr);
        ctx.fillStyle = '#fff';
        ctx.fillRect(0, 0, pageW, pageH);
        ctx.textBaseline = 'top';

        // 表头（工作表名 + 页码）
        ctx.fillStyle = '#555';
        ctx.font = '9pt' + fonts;
        ctx.fillText(name + (pageRanges.length > 1 ? '  (' + (pi + 1) + '/' + pageRanges.length + ')' : ''), margin, margin - 14);

        // 行 y 偏移
        const yOf = r => margin + (L.rows[r].y - L.rows[r0].y);
        // 列 x 偏移
        const xOf = c => margin + L.cols[c].x * scale;

        // 绘制单元格
        for (let r = r0; r < r1; r++) {
          const y = yOf(r);
          const h = rowHeights[r];
          for (let c = 0; c < L.colCount; c++) {
            if (L.covered.has(r + ',' + c)) continue;
            const m = L.mergeStart.get(r + ',' + c);
            let w = colW[c];
            let hh = h;
            if (m && m.r1 < r1) {
              w = colW.slice(c, m.c1 + 1).reduce((a, b) => a + b, 0);
              hh = 0;
              for (let rr = r; rr <= m.r1; rr++) hh += rowHeights[rr];
            } else if (m) {
              w = colW.slice(c, m.c1 + 1).reduce((a, b) => a + b, 0);
            }
            const x = xOf(c);
            // 边框
            ctx.strokeStyle = '#c9cdd6';
            ctx.lineWidth = 0.6;
            ctx.strokeRect(x, y, w, hh);
            // 文本
            const { text, num, bold } = L.cellText(r, c);
            if (!text) continue;
            ctx.save();
            ctx.beginPath();
            ctx.rect(x + 2, y + 1, Math.max(1, w - 4), Math.max(1, hh - 2));
            ctx.clip();
            ctx.fillStyle = '#16181d';
            ctx.font = (bold ? '700 ' : '') + '10pt' + fonts;
            const lines = wrapTextLines(ctx, text, Math.max(6, w - 4));
            const maxLines = Math.max(1, Math.floor((hh - 2) / 12.6));
            const show = lines.slice(0, maxLines);
            const startY = y + Math.max(0, (hh - show.length * 12.6) / 2);
            show.forEach((line, li) => {
              if (num) {
                ctx.textAlign = 'right';
                ctx.fillText(line, x + w - 3, startY + li * 12.6);
                ctx.textAlign = 'left';
              } else {
                ctx.fillText(line, x + 3, startY + li * 12.6);
              }
            });
            ctx.restore();
          }
        }
        pages.push({ canvas, pageW, pageH, landscape });
      });
    }
    if (!pages.length) throw new Error('这个表格文件里没有可渲染的内容');

    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({ unit: 'pt', format: [pages[0].pageW, pages[0].pageH], orientation: pages[0].landscape ? 'landscape' : 'portrait', compress: true });
    pages.forEach((p, i) => {
      if (i) pdf.addPage([p.pageW, p.pageH], p.landscape ? 'landscape' : 'portrait');
      pdf.addImage(p.canvas.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, p.pageW, p.pageH, undefined, 'FAST');
    });
    pdf.setProperties({ creator: 'Local PDF Toolbox', title: opts.title || 'spreadsheet' });
    return { blob: pdf.output('blob'), pages: pages.length };
  };

  /* ==========================================================
     5.2 PPTX 真实版式渲染（形状坐标 / 字号 / 颜色 / 图片 / 表格）
     ========================================================== */
  const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const EMU_PX = 1 / 9525;   // 96 dpi

  function parseRels(xml) {
    const map = {};
    if (!xml) return map;
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    Array.from(doc.getElementsByTagNameNS('*', 'Relationship')).forEach(r => {
      map[r.getAttribute('Id')] = r.getAttribute('Target');
    });
    return map;
  }

  function qAll(el, name) {
    return el ? Array.from(el.getElementsByTagNameNS('*', name)) : [];
  }
  function qOne(el, name) {
    const a = qAll(el, name);
    return a.length ? a[0] : null;
  }
  function attrNum(el, name, dflt) {
    if (!el) return dflt;
    const v = el.getAttribute(name);
    return v == null || v === '' ? dflt : parseFloat(v);
  }
  function fillColor(el) {
    if (!el) return null;
    const sf = qOne(el, 'solidFill');
    if (!sf) return null;
    const srgb = qOne(sf, 'srgbClr');
    if (srgb) return '#' + srgb.getAttribute('val');
    const scheme = qOne(sf, 'schemeClr');
    if (scheme) {
      const map = { tx1: '#000000', tx2: '#44546a', bg1: '#ffffff', bg2: '#e7e6e6', accent1: '#ff4b3e', accent2: '#ed7d31', accent3: '#a5a5a5', accent4: '#ffc000', accent5: '#5b9bd5', accent6: '#70ad47' };
      return map[scheme.getAttribute('val')] || '#333333';
    }
    return null;
  }

  function xfrmOf(el) {
    const x = qOne(el, 'xfrm');
    if (!x) return null;
    const off = qOne(x, 'off'), ext = qOne(x, 'ext');
    if (!off || !ext) return null;
    return {
      x: attrNum(off, 'x', 0) * EMU_PX,
      y: attrNum(off, 'y', 0) * EMU_PX,
      w: attrNum(ext, 'cx', 0) * EMU_PX,
      h: attrNum(ext, 'cy', 0) * EMU_PX,
    };
  }

  /** 画一个文本框（支持多段 + 混排 run） */
  function drawTextBox(ctx, txBody, box, scale) {
    if (!txBody) return;
    const bodyPr = qOne(txBody, 'bodyPr');
    const anchor = bodyPr ? bodyPr.getAttribute('anchor') : 't';
    const paras = qAll(txBody, 'p');
    const lines = [];
    for (const p of paras) {
      const pPr = qOne(p, 'pPr');
      const algn = pPr ? pPr.getAttribute('algn') : 'l';
      const bullet = pPr && (qOne(pPr, 'buChar') || qOne(pPr, 'buAutoNum') || qOne(pPr, 'buBlip'));
      const runs = qAll(p, 'r').map(r => {
        const rPr = qOne(r, 'rPr');
        const t = qOne(r, 't');
        return {
          text: t ? t.textContent : '',
          size: rPr ? attrNum(rPr, 'sz', 1800) / 100 : 18,
          bold: rPr ? rPr.getAttribute('b') === '1' : false,
          italic: rPr ? rPr.getAttribute('i') === '1' : false,
          color: (rPr && fillColor(qOne(rPr, 'solidFill'))) || (qOne(p, 'rPr') ? null : null) || '#26282e',
        };
      }).filter(r => r.text);
      if (!runs.length) continue;
      lines.push({ runs, algn, bullet: !!bullet });
    }
    if (!lines.length) return;
    ctx.save();
    ctx.beginPath();
    ctx.rect(box.x, box.y, box.w, Math.max(4, box.h));
    ctx.clip();
    // 计算总高
    let totalH = 0;
    lines.forEach(l => {
      const maxSz = Math.max.apply(null, l.runs.map(r => r.size));
      l.h = maxSz * 1.28;
      totalH += l.h;
    });
    let y = box.y;
    if (anchor === 'ctr') y = box.y + (box.h - totalH) / 2;
    else if (anchor === 'b') y = box.y + box.h - totalH;
    ctx.textBaseline = 'top';
    for (const l of lines) {
      const maxSz = Math.max.apply(null, l.runs.map(r => r.size));
      let x = box.x;
      if (l.algn === 'ctr') {
        const wSum = l.runs.reduce((n, r) => n + measureRun(ctx, r).width, 0);
        x = box.x + (box.w - wSum) / 2;
      } else if (l.algn === 'r') {
        const wSum = l.runs.reduce((n, r) => n + measureRun(ctx, r).width, 0);
        x = box.x + box.w - wSum;
      }
      if (l.bullet) {
        ctx.font = maxSz + 'px "Microsoft YaHei","PingFang SC",sans-serif';
        ctx.fillStyle = '#26282e';
        ctx.fillText('•', x, y + (l.h - maxSz) / 2);
        x += maxSz * 0.8;
      }
      for (const r of l.runs) {
        ctx.font = (r.bold ? '700 ' : '') + (r.italic ? 'italic ' : '') + r.size + 'px "Microsoft YaHei","PingFang SC",sans-serif';
        ctx.fillStyle = r.color || '#26282e';
        ctx.fillText(r.text, x, y + (l.h - r.size * 1.28) / 2 + (l.h - l.h) );
        x += measureRun(ctx, r).width;
      }
      y += l.h;
    }
    ctx.restore();
  }

  function measureRun(ctx, r) {
    ctx.save();
    ctx.font = (r.bold ? '700 ' : '') + (r.italic ? 'italic ' : '') + r.size + 'px "Microsoft YaHei","PingFang SC",sans-serif';
    const w = ctx.measureText(r.text).width;
    ctx.restore();
    return { width: w };
  }

  Office.pptxToPages = async function (file) {
    const zip = await JSZip.loadAsync(await SP.readArrayBuffer(file));
    const presXml = await zip.file('ppt/presentation.xml').async('string');
    const pres = new DOMParser().parseFromString(presXml, 'application/xml');
    const sldSz = qOne(pres, 'sldSz');
    const Wpx = (attrNum(sldSz, 'cx', 9144000)) * EMU_PX;
    const Hpx = (attrNum(sldSz, 'cy', 6858000)) * EMU_PX;
    const presRels = parseRels(await (zip.file('ppt/_rels/presentation.xml.rels') || { async: async () => '' }).async('string'));
    const slideIds = qAll(pres, 'sldId').map(e => e.getAttributeNS(R_NS, 'id'));
    const slidePaths = slideIds.map(id => {
      const t = presRels[id] || '';
      return 'ppt/' + t.replace(/^\.\.\//, '');
    }).filter(p => zip.file(p));

    const pages = [];
    const dpr = 2;
    const dbg = { shapes: 0, texts: 0, pics: 0, chars: 0, slides: slidePaths.length };
    for (const path of slidePaths) {
      const xml = await zip.file(path).async('string');
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const relsPath = path.replace(/slides\/([^/]+)$/, 'slides/_rels/$1.rels');
      const slideRels = parseRels(zip.file(relsPath) ? await zip.file(relsPath).async('string') : '');

      // 占位符位置继承：从 slideLayout 读取同名 ph 的 xfrm
      const layoutPh = {};
      const layoutTarget = Object.values(slideRels).find(t => /slideLayout\d+\.xml$/.test(t));
      if (layoutTarget) {
        const layoutPath = 'ppt/' + layoutTarget.replace(/^\.\.\//, '');
        const layoutDoc = zip.file(layoutPath)
          ? new DOMParser().parseFromString(await zip.file(layoutPath).async('string'), 'application/xml')
          : null;
        // 再往上找 slideMaster —— layout 里常常也没有 xfrm，位置写在 master 上
        const masterPh = {};
        const layoutRelsPath = layoutPath.replace(/slideLayouts\/([^/]+)$/, 'slideLayouts/_rels/$1.rels');
        if (zip.file(layoutRelsPath)) {
          const lr = parseRels(await zip.file(layoutRelsPath).async('string'));
          const mt = Object.values(lr).find(t => /slideMaster\d+\.xml$/.test(t));
          if (mt) {
            const mp = 'ppt/' + mt.replace(/^\.\.\//, '');
            if (zip.file(mp)) {
              const md = new DOMParser().parseFromString(await zip.file(mp).async('string'), 'application/xml');
              for (const msp of qAll(md, 'sp')) {
                const ph = qOne(msp, 'ph');
                const bx = xfrmOf(msp);
                if (!ph || !bx) continue;
                masterPh[(ph.getAttribute('type') || 'body') + '#' + (ph.getAttribute('idx') || '0')] = bx;
              }
            }
          }
        }
        if (layoutDoc) {
          for (const lsp of qAll(layoutDoc, 'sp')) {
            const ph = qOne(lsp, 'ph');
            if (!ph) continue;
            const key = (ph.getAttribute('type') || 'body') + '#' + (ph.getAttribute('idx') || '0');
            const bx = xfrmOf(lsp) || masterPh[key] || null;
            if (bx) layoutPh[key] = bx;
          }
        }
      }
      const boxFor = (node) => {
        const own = xfrmOf(node);
        if (own) return own;
        const ph = qOne(node, 'ph');
        if (!ph) return null;
        const type = ph.getAttribute('type') || 'body';
        const key = type + '#' + (ph.getAttribute('idx') || '0');
        if (layoutPh[key]) return layoutPh[key];
        for (const k of Object.keys(layoutPh)) if (k.startsWith(type + '#')) return layoutPh[k];
        // 最后兜底：经典版式位置（EMU）
        const isTitle = /title/i.test(type);
        const em = 9525;
        if (isTitle) {
          return { x: (0.6 * 914400) * EMU_PX, y: (0.5 * 914400) * EMU_PX, w: Wpx - (1.2 * 914400) * EMU_PX, h: (1.3 * 914400) * EMU_PX };
        }
        return { x: (0.6 * 914400) * EMU_PX, y: (1.9 * 914400) * EMU_PX, w: Wpx - (1.2 * 914400) * EMU_PX, h: Hpx - (2.6 * 914400) * EMU_PX };
      };

      const canvas = document.createElement('canvas');
      canvas.width = Math.round(Wpx * dpr);
      canvas.height = Math.round(Hpx * dpr);
      const ctx = canvas.getContext('2d');
      ctx.scale(dpr, dpr);
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, Wpx, Hpx);

      // 背景
      const bg = qOne(doc, 'bg');
      if (bg) {
        const c = fillColor(qOne(bg, 'bgPr') || bg);
        if (c) { ctx.fillStyle = c; ctx.fillRect(0, 0, Wpx, Hpx); }
      }

      // 遍历形状（含组合）
      const spTree = qOne(doc, 'spTree');
      const drawShape = async (node) => {
        const tag = node.localName;
        if (tag === 'grpSp') {
          for (const ch of Array.from(node.children)) await drawShape(ch);
          return;
        }
        if (tag === 'sp') {
          dbg.shapes++;
          const box = boxFor(node);
          if (!box) { dbg.shapes--; return; }
          const spPr = qOne(node, 'spPr');
          const geom = qOne(spPr, 'prstGeom');
          const geomName = geom ? geom.getAttribute('prst') : 'rect';
          const fill = fillColor(qOne(spPr, 'solidFill'));
          const ln = qOne(spPr, 'ln');
          const lineColor = ln ? fillColor(qOne(ln, 'solidFill')) : null;
          if (fill && geomName !== 'line') {
            ctx.fillStyle = fill;
            if (geomName === 'ellipse') {
              ctx.beginPath();
              ctx.ellipse(box.x + box.w / 2, box.y + box.h / 2, box.w / 2, box.h / 2, 0, 0, Math.PI * 2);
              ctx.fill();
            } else {
              ctx.fillRect(box.x, box.y, box.w, box.h);
            }
          }
          if (lineColor) {
            ctx.strokeStyle = lineColor;
            ctx.lineWidth = Math.max(0.5, attrNum(ln, 'w', 12700) * EMU_PX);
            ctx.strokeRect(box.x, box.y, box.w, box.h);
          }
          const tb = qOne(node, 'txBody');
          if (tb) { dbg.texts++; dbg.chars += qAll(tb, 't').reduce((n, t) => n + t.textContent.length, 0); }
          drawTextBox(ctx, tb, box);
          return;
        }
        if (tag === 'pic') {
          dbg.pics++;
          const box = boxFor(node);
          const blip = qOne(node, 'blip');
          const rid = blip ? blip.getAttributeNS(R_NS, 'embed') : null;
          const target = rid ? slideRels[rid] : null;
          if (!box || !target) return;
          const mediaPath = 'ppt/' + target.replace(/^\.\.\//, '');
          const f = zip.file(mediaPath);
          if (!f) return;
          const blob = await f.async('blob');
          const dataUrl = await new Promise(res => {
            const fr = new FileReader();
            fr.onload = () => res(fr.result);
            fr.readAsDataURL(blob);
          });
          const img = await SP.loadImageEl(dataUrl);
          try { ctx.drawImage(img, box.x, box.y, box.w, box.h); } catch (e) { }
          return;
        }
        if (tag === 'graphicFrame') {
          const box = boxFor(node);
          const tbl = qOne(node, 'tbl');
          if (!tbl || !box) return;
          const cols = qAll(tbl, 'gridCol').map(c => attrNum(c, 'w', 1000000) * EMU_PX);
          const rows = qAll(tbl, 'tr');
          let y = box.y;
          rows.forEach(tr => {
            const hPx = attrNum(tr, 'h', 370000) * EMU_PX;
            let x = box.x;
            const cells = qAll(tr, 'tc');
            cells.forEach((tc, ci) => {
              const wPx = cols[ci] || (box.w / Math.max(1, cells.length));
              const fill = fillColor(qOne(tc, 'solidFill'));
              if (fill) { ctx.fillStyle = fill; ctx.fillRect(x, y, wPx, hPx); }
              ctx.strokeStyle = '#c9cdd6';
              ctx.lineWidth = 0.7;
              ctx.strokeRect(x, y, wPx, hPx);
              const tb = qOne(tc, 'txBody');
              if (tb) drawTextBox(ctx, tb, { x: x + 3, y: y + 2, w: wPx - 6, h: hPx - 4 });
              x += wPx;
            });
            y += hPx;
          });
          return;
        }
        if (tag === 'cxnSp') {
          const box = xfrmOf(node);
          if (!box) return;
          ctx.strokeStyle = fillColor(qOne(qOne(node, 'spPr'), 'solidFill')) || '#888';
          ctx.lineWidth = 1;
          ctx.beginPath();
          ctx.moveTo(box.x, box.y);
          ctx.lineTo(box.x + box.w, box.y + box.h);
          ctx.stroke();
        }
      };
      if (spTree) for (const ch of Array.from(spTree.children)) await drawShape(ch);

      // 页码
      ctx.fillStyle = '#9aa0aa';
      ctx.font = '10px "Microsoft YaHei",sans-serif';
      ctx.fillText(String(pages.length + 1), Wpx - 36, Hpx - 18);
      pages.push({ canvas, W: Wpx, H: Hpx });
    }

    if (!pages.length) throw new Error('这个 PPT 没有可渲染的幻灯片');
    return { pages, debug: dbg };
  };

  Office.pptxToPdf = async function (file, opts) {
    opts = opts || {};
    const { pages, debug } = await Office.pptxToPages(file);
    const { jsPDF } = window.jspdf;
    const wPt = pages[0].W * CSS_PX_TO_PT, hPt = pages[0].H * CSS_PX_TO_PT;
    const pdf = new jsPDF({ unit: 'pt', format: [wPt, hPt], orientation: wPt > hPt ? 'landscape' : 'portrait', compress: true });
    pages.forEach((p, i) => {
      if (i) pdf.addPage([wPt, hPt], wPt > hPt ? 'landscape' : 'portrait');
      pdf.addImage(p.canvas.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, wPt, hPt, undefined, 'FAST');
    });
    pdf.setProperties({ creator: 'Local PDF Toolbox', title: opts.title || 'presentation' });
    return { blob: pdf.output('blob'), pages: pages.length, debug };
  };

  /* ==========================================================
     5.3 通用块排版（blocks -> PDF）
     ========================================================== */

  async function layoutToCanvases(blocks, opts) {
    opts = opts || {};
    const pageW = opts.pageW || A4.w;
    const pageH = opts.pageH || A4.h;
    const margin = opts.margin == null ? 56 : opts.margin;
    const dpr = 2;
    const cw = Math.round(pageW * dpr), chh = Math.round(pageH * dpr);
    const pages = [];
    let canvas = null, ctx = null, y = 0;

    const newPage = () => {
      canvas = document.createElement('canvas');
      canvas.width = cw; canvas.height = chh;
      ctx = canvas.getContext('2d');
      ctx.fillStyle = opts.background || '#ffffff';
      ctx.fillRect(0, 0, cw, chh);
      ctx.textBaseline = 'top';
      pages.push(canvas);
      y = margin * dpr;
    };
    newPage();

    const fonts = ',"PingFang SC","Microsoft YaHei","Noto Sans SC","Segoe UI",sans-serif';
    const measure = (text, size, bold) => {
      ctx.font = `${bold ? '700 ' : ''}${size * dpr}px${fonts}`;
      return ctx.measureText(text).width;
    };

    const drawWrapped = (text, size, color, bold, indent, lineH) => {
      const maxW = cw - margin * 2 * dpr - indent;
      const chars = String(text).split('');
      let line = '';
      const flush = () => {
        if (y + lineH > chh - margin * dpr) newPage();
        ctx.font = `${bold ? '700 ' : ''}${size * dpr}px${fonts}`;
        ctx.fillStyle = color;
        ctx.fillText(line, margin * dpr + indent, y);
        y += lineH;
        line = '';
      };
      // 中文按字符断行，英文按词
      const tokens = String(text).match(/[\u4e00-\u9fff\u3000-\u303f]|[A-Za-z0-9_@.\-\/]+|\S|\s+/g) || [text];
      for (const tk of tokens) {
        const test = line + tk;
        if (measure(test, size, bold) > maxW && line) { flush(); line = tk.trim() === '' ? '' : tk; }
        else line = test;
      }
      if (line) flush();
    };

    for (const b of blocks) {
      if (b.pageBreak && pages.length) newPage();
      if (b.table) {
        const rows = b.table;
        const cols = Math.max(1, ...rows.map(r => r.length));
        const colW = (cw - margin * 2 * dpr) / cols;
        const rowH = 22 * dpr;
        for (const row of rows) {
          if (y + rowH > chh - margin * dpr) newPage();
          ctx.strokeStyle = '#d0d4dc';
          ctx.lineWidth = 1;
          row.forEach((cell, ci) => {
            const x = margin * dpr + ci * colW;
            ctx.strokeRect(x, y, colW, rowH);
            ctx.fillStyle = '#16181d';
            ctx.font = `${13 * dpr}px${fonts}`;
            let txt = String(cell);
            while (ctx.measureText(txt).width > colW - 8 * dpr && txt.length > 1) txt = txt.slice(0, -1);
            ctx.fillText(txt, x + 4 * dpr, y + 5 * dpr);
          });
          y += rowH;
        }
        y += 10 * dpr;
        continue;
      }
      const style = b.style || 'p';
      const size = b.size || (style === 'h1' ? 26 : style === 'h2' ? 19 : 13);
      const bold = style === 'h1' || style === 'h2' || !!b.bold;
      const color = b.color || (style === 'h1' || style === 'h2' ? '#16181d' : '#26282e');
      const lineH = size * dpr * 1.55;
      if (style === 'h1' || style === 'h2') y += 8 * dpr;
      drawWrapped(b.text, size, color, bold, style === 'li' ? 16 * dpr : 0, lineH);
      y += (style === 'h1' ? 6 : style === 'h2' ? 4 : 2) * dpr;
    }
    return { pages, pageW, pageH };
  }

  /** blocks -> PDF Blob */
  Office.blocksToPdf = async function (blocks, opts) {
    opts = opts || {};
    const { pages, pageW, pageH } = await layoutToCanvases(blocks, opts);
    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({
      unit: 'pt', format: [pageW, pageH], orientation: pageW > pageH ? 'landscape' : 'portrait',
      compress: true,
    });
    for (let i = 0; i < pages.length; i++) {
      if (i) pdf.addPage([pageW, pageH], pageW > pageH ? 'landscape' : 'portrait');
      const data = pages[i].toDataURL('image/jpeg', 0.92);
      pdf.addImage(data, 'JPEG', 0, 0, pageW, pageH, undefined, 'FAST');
    }
    if (opts.title) pdf.setProperties({ title: opts.title, creator: 'Local PDF Toolbox' });
    return pdf.output('blob');
  };

  /** HTML -> PDF（用于 docx/html 内容，走 html2canvas 保真） */
  Office.htmlToPdf = async function (html, opts) {
    opts = opts || {};
    const holder = document.createElement('div');
    holder.style.cssText = 'position:fixed;left:-9999px;top:0;width:794px;background:#fff;color:#111;' +
      'font-family:"Microsoft YaHei","PingFang SC",Arial,sans-serif;font-size:15px;line-height:1.7;padding:40px;';
    holder.innerHTML = html;
    document.body.appendChild(holder);
    try {
      const canvas = await window.html2canvas(holder, { scale: 2, backgroundColor: '#ffffff', useCORS: true });
      const { jsPDF } = window.jspdf;
      const pdf = new jsPDF({ unit: 'pt', format: 'a4', compress: true });
      const pw = pdf.internal.pageSize.getWidth();
      const ph = pdf.internal.pageSize.getHeight();
      const imgW = pw, imgH = canvas.height * (pw / canvas.width);
      let remaining = imgH, pos = 0;
      if (imgH <= ph) {
        pdf.addImage(canvas.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, imgW, imgH, undefined, 'FAST');
      } else {
        // 切片分页
        const sliceH = Math.floor(canvas.width * (ph / pw));
        while (pos < canvas.height) {
          const h = Math.min(sliceH, canvas.height - pos);
          const part = document.createElement('canvas');
          part.width = canvas.width; part.height = h;
          part.getContext('2d').drawImage(canvas, 0, pos, canvas.width, h, 0, 0, canvas.width, h);
          if (pos > 0) pdf.addPage();
          pdf.addImage(part.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, imgW, h * (pw / canvas.width), undefined, 'FAST');
          pos += h;
        }
      }
      if (opts.title) pdf.setProperties({ title: opts.title, creator: 'Local PDF Toolbox' });
      return pdf.output('blob');
    } finally {
      holder.remove();
    }
  };

  /** 文本 -> PDF（纯文本按行，可选字号 / 页面） */
  Office.textToPdf = function (text, opts) {
    opts = opts || {};
    const blocks = String(text).split(/\r?\n/).map(line => {
      const t = line.trim();
      if (!t) return { text: ' ', style: 'p' };
      return { text: line, style: 'p', size: opts.size || 12 };
    });
    return Office.blocksToPdf(blocks, { title: opts.title, pageW: opts.pageW, pageH: opts.pageH, margin: opts.margin });
  };

  /** CSV -> PDF（表格） */
  Office.csvToPdf = async function (text, opts) {
    opts = opts || {};
    const delim = opts.delimiter || (text.split('\n')[0].includes('\t') ? '\t' : ',');
    const rows = [];
    // 简单 CSV 解析（支持引号）
    let row = [], cell = '', inQ = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (inQ) {
        if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
        else if (c === '"') inQ = false;
        else cell += c;
      } else if (c === '"') inQ = true;
      else if (c === delim) { row.push(cell); cell = ''; }
      else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
      else if (c !== '\r') cell += c;
    }
    if (cell || row.length) { row.push(cell); rows.push(row); }
    return Office.blocksToPdf([{ table: rows }], { title: opts.title });
  };

  SP.Office = Office;
})(window.SP);
