/* ============================================================
   docparse.js — 旧版 Word(.doc, Word 97-2003 二进制) 解析
   自实现 OLE2/CFB 容器 + Word FIB + piece table(CLX) 文本抽取。
   说明：.doc 的版式信息分散在 PAPX/CHPX 的 FKP 页中，这里做
   “文字 + 段落”级还原；需要像素级一致请另存为 .docx。
   ============================================================ */
window.SP = window.SP || {};
(function (SP) {
  'use strict';

  const DocParse = {};

  const FREESECT = 0xFFFFFFFF, ENDOFCHAIN = 0xFFFFFFFE, FATSECT = 0xFFFFFFFD, DIFSECT = 0xFFFFFFFC;

  /* ---------------- CFB（复合文档）解析 ---------------- */
  function parseCFB(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const sig = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    for (let i = 0; i < 8; i++) if (u8[i] !== sig[i]) throw new Error('不是 OLE2 复合文档（.doc）');

    const sectorSize = 1 << dv.getUint16(0x1E, true);
    const miniSize = 1 << dv.getUint16(0x20, true);
    const numFatSectors = dv.getUint32(0x2C, true);
    const firstDirSector = dv.getUint32(0x30, true);
    const miniCutoff = dv.getUint32(0x38, true);
    const firstMiniFatSector = dv.getUint32(0x3C, true);
    const numMiniFatSectors = dv.getUint32(0x40, true);
    const firstDifatSector = dv.getUint32(0x44, true);
    const numDifatSectors = dv.getUint32(0x48, true);

    const sectorOffset = s => (s + 1) * sectorSize;
    const inRange = (off, len) => off >= 0 && off + len <= u8.length;

    // DIFAT
    const difat = [];
    for (let i = 0; i < 109; i++) difat.push(dv.getUint32(0x4C + i * 4, true));
    let sec = firstDifatSector;
    for (let i = 0; i < numDifatSectors && sec !== ENDOFCHAIN && sec !== FREESECT; i++) {
      const off = sectorOffset(sec);
      if (!inRange(off, sectorSize)) break;
      const per = sectorSize / 4 - 1;
      for (let j = 0; j < per; j++) difat.push(dv.getUint32(off + j * 4, true));
      sec = dv.getUint32(off + sectorSize - 4, true);
    }

    // FAT
    const fat = [];
    for (let i = 0; i < numFatSectors; i++) {
      const s = difat[i];
      if (s === undefined || s >= FATSECT) continue;
      const off = sectorOffset(s);
      if (!inRange(off, sectorSize)) continue;
      for (let j = 0; j < sectorSize / 4; j++) fat.push(dv.getUint32(off + j * 4, true));
    }

    function chain(start, limitBytes) {
      const parts = [];
      let s = start, guard = 0;
      while (s !== ENDOFCHAIN && s !== FREESECT && s < fat.length && guard++ < 1e6) {
        const off = sectorOffset(s);
        if (!inRange(off, sectorSize)) break;
        parts.push(off);
        s = fat[s];
      }
      let total = 0;
      for (const off of parts) total += sectorSize;
      const out = new Uint8Array(Math.min(total, limitBytes || total));
      let w = 0;
      for (const off of parts) {
        const n = Math.min(sectorSize, out.length - w);
        if (n <= 0) break;
        out.set(u8.subarray(off, off + n), w);
        w += n;
      }
      return out;
    }

    // 目录项
    const dirBytes = chain(firstDirSector);
    const entries = [];
    for (let p = 0; p + 128 <= dirBytes.length; p += 128) {
      const nameLen = new DataView(dirBytes.buffer, dirBytes.byteOffset + p + 0x40, 2).getUint16(0, true);
      let name = '';
      if (nameLen > 2 && nameLen <= 64) {
        for (let k = 0; k < nameLen - 2; k += 2) {
          const code = dirBytes[p + k] | (dirBytes[p + k + 1] << 8);
          if (code) name += String.fromCharCode(code);
        }
      }
      const type = dirBytes[p + 0x42];
      const dvv = new DataView(dirBytes.buffer, dirBytes.byteOffset + p, 128);
      const start = dvv.getUint32(0x74, true);
      const sizeLo = dvv.getUint32(0x78, true);
      const sizeHi = dvv.getUint32(0x7C, true);
      entries.push({ name, type, start, size: sizeHi * 4294967296 + sizeLo });
      if (type === 0) break;
    }
    const root = entries.find(e => e.type === 5);
    const miniStream = root ? chain(root.start, root.size) : new Uint8Array(0);

    // MiniFAT
    const miniFatBytes = numMiniFatSectors ? chain(firstMiniFatSector) : new Uint8Array(0);
    const miniFatDv = new DataView(miniFatBytes.buffer, miniFatBytes.byteOffset, miniFatBytes.byteLength);
    const miniFat = [];
    for (let i = 0; i + 4 <= miniFatBytes.length; i += 4) miniFat.push(miniFatDv.getUint32(i, true));

    function readMini(start, size) {
      const out = new Uint8Array(size);
      let s = start, w = 0, guard = 0;
      while (s !== ENDOFCHAIN && s !== FREESECT && s < miniFat.length && w < size && guard++ < 1e6) {
        const off = s * miniSize;
        const n = Math.min(miniSize, size - w);
        if (off + n > miniStream.length) {
          out.set(miniStream.subarray(off, Math.min(miniStream.length, off + n)), w);
          break;
        }
        out.set(miniStream.subarray(off, off + n), w);
        w += n;
        s = miniFat[s];
      }
      return out;
    }

    function readStream(name) {
      const e = entries.find(x => x.name === name && x.type === 2);
      if (!e) return null;
      if (e.size < miniCutoff && miniStream.length) return readMini(e.start, e.size);
      return chain(e.start, e.size);
    }

    return { entries, readStream, sectorSize };
  }

  /* ---------------- FIB / CLX ---------------- */
  function parseFib(word) {
    const dv = new DataView(word.buffer, word.byteOffset, word.byteLength);
    const wIdent = dv.getUint16(0, true);
    if (wIdent !== 0xA5EC && wIdent !== 0xA5DC) throw new Error('不是 Word 文档（FIB 标识不符）');
    const nFib = dv.getUint16(2, true);
    const flags = dv.getUint16(0x0A, true);
    const fWhichTblStm = (flags & 0x0200) !== 0;
    const fEncrypted = (flags & 0x0100) !== 0;
    if (fEncrypted) throw new Error('这个 .doc 设有打开密码，无法解析');

    let p = 32;
    const csw = dv.getUint16(p, true); p += 2 + csw * 2;
    const cslw = dv.getUint16(p, true); p += 2;
    const rglwStart = p;
    p += cslw * 4;
    const cbRgFcLcb = dv.getUint16(p, true); p += 2;
    const fcLcbStart = p;

    const ccpText = dv.getUint32(rglwStart + 12, true);
    const ccpFtn = dv.getUint32(rglwStart + 16, true);
    // FcLcb97 index 33 = fcClx/lcbClx
    const fcClx = dv.getUint32(fcLcbStart + 33 * 8, true);
    const lcbClx = dv.getUint32(fcLcbStart + 33 * 8 + 4, true);
    return { nFib, fWhichTblStm, ccpText, ccpFtn, fcClx, lcbClx, base: { csw, cslw, cbRgFcLcb } };
  }

  /** 解析 Clx -> [{cpStart, cpEnd, fc, compressed}] */
  function parsePieceTable(table, fcClx, lcbClx) {
    if (!lcbClx || fcClx + lcbClx > table.length) throw new Error('文档片段表损坏（CLX）');
    const dv = new DataView(table.buffer, table.byteOffset, table.byteLength);
    let p = fcClx;
    // Prc（属性）可跳过
    let guard = 0;
    while (table[p] === 0x01 && guard++ < 100) {
      const cb = dv.getInt16(p + 1, true);
      p += 3 + cb;
    }
    if (table[p] !== 0x02) throw new Error('文档片段表格式异常（缺少 Pcdt）');
    const lcb = dv.getUint32(p + 1, true);
    const plc = p + 5;
    const n = (lcb - 4) / 12;
    if (!(n > 0) || n > 100000) throw new Error('文档片段数异常: ' + n);
    const pieces = [];
    for (let i = 0; i < n; i++) {
      const cpStart = dv.getUint32(plc + i * 4, true);
      const cpEnd = dv.getUint32(plc + (i + 1) * 4, true);
      const pcd = plc + (n + 1) * 4 + i * 8;
      const fcv = dv.getUint32(pcd + 2, true);
      const compressed = (fcv & 0x40000000) !== 0;
      let fc = fcv & 0x3FFFFFFF;
      if (compressed) fc = fc / 2;
      pieces.push({ cpStart, cpEnd, fc, compressed });
    }
    return pieces;
  }

  /** 提取正文（含域代码处理） */
  function extractText(word, pieces) {
    const parts = [];
    for (const pc of pieces) {
      const chars = pc.cpEnd - pc.cpStart;
      if (chars <= 0) continue;
      if (pc.compressed) {
        const end = Math.min(word.length, pc.fc + chars);
        for (let i = pc.fc; i < end; i++) parts.push(String.fromCharCode(word[i]));
      } else {
        const end = Math.min(word.length, pc.fc + chars * 2);
        for (let i = pc.fc; i + 1 < end; i += 2) parts.push(String.fromCharCode(word[i] | (word[i + 1] << 8)));
      }
    }
    return parts.join('');
  }

  /** 清理 Word 控制字符 -> 纯段落文本 */
  function cleanWordText(raw) {
    let out = '';
    let inField = 0;          // 0x13 开始，0x14 分隔，0x15 结束
    let skipInstr = false;
    for (let i = 0; i < raw.length; i++) {
      const c = raw.charCodeAt(i);
      if (c === 0x13) { inField++; skipInstr = true; continue; }
      if (c === 0x14) { skipInstr = false; continue; }
      if (c === 0x15) { inField = Math.max(0, inField - 1); skipInstr = false; continue; }
      if (skipInstr) continue;
      if (c === 0x0D) { out += '\n'; continue; }            // 段落
      if (c === 0x07) { out += '\n'; continue; }            // 单元格/行结束
      if (c === 0x0B || c === 0x0C) { out += '\n'; continue; } // 换行/分页
      if (c === 0x09) { out += '\t'; continue; }
      if (c === 0x1E) { out += '-'; continue; }
      if (c === 0x1F || c === 0x01 || c === 0x08 || c === 0x02 || c === 0x05) continue; // 图/对象等
      if (c < 0x20 && c !== 0x0A) continue;
      out += raw[i];
    }
    return out.replace(/\u0000/g, '');
  }

  /* ---------------- 对外接口 ---------------- */
  DocParse.isOle = function (u8) {
    return u8 && u8.length > 8 && u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0;
  };

  DocParse.toBlocks = async function (arrayBuffer) {
    const u8 = new Uint8Array(arrayBuffer);
    if (!DocParse.isOle(u8)) throw new Error('不是 .doc 复合文档格式');
    const cfb = parseCFB(u8);
    const word = cfb.readStream('WordDocument');
    if (!word) throw new Error('文件里没有 WordDocument 流，可能不是 Word 文档');
    const fib = parseFib(word);
    const tableName = fib.fWhichTblStm ? '1Table' : '0Table';
    let table = cfb.readStream(tableName);
    if (!table) table = cfb.readStream('1Table') || cfb.readStream('0Table');
    if (!table) throw new Error('缺少 Table 流');

    const pieces = parsePieceTable(table, fib.fcClx, fib.lcbClx);
    const raw = extractText(word, pieces);
    const text = cleanWordText(raw);

    const blocks = [];
    const lines = text.split('\n');
    let empty = 0;
    for (const line of lines) {
      const t = line.replace(/\s+$/, '');
      if (!t.trim()) {
        empty++;
        if (empty <= 1) blocks.push({ text: ' ', style: 'p', size: 11 });
        continue;
      }
      empty = 0;
      blocks.push({ text: t, style: 'p', size: 11.5 });
    }
    // 去掉末尾多余空行
    while (blocks.length && !blocks[blocks.length - 1].text.trim()) blocks.pop();
    return blocks;
  };

  /** 兼容：直接返回纯文本 */
  DocParse.toText = async function (arrayBuffer) {
    const blocks = await DocParse.toBlocks(arrayBuffer);
    return blocks.map(b => b.text).join('\n');
  };

  SP.DocParse = DocParse;
})(window.SP);
