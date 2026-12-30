// Read-only support for the exported BIFF8 and OOXML weekly lists.
// No macros, formulas, external references or embedded objects are executed.
(() => {
  'use strict';
  const MiB = 1024 * 1024;
  const fail = reason => { throw new Error(reason); };
  const invalid = () => fail('工作簿内容不完整或不受支持，请在 Excel 中另存为标准 .xlsx。');
  const date1904 = () => fail('不支持 1904 日期系统，请转换为 1900 日期系统再导入。');
  const encrypted = () => fail('不支持加密的工作簿，请选择有权限读取的未加密副本。');
  const formulaError = () => fail('明细中有错误值或未计算的公式，请在 Excel 中检查、重新计算并保存。');
  const tooLarge = () => fail('工作簿或数据区域过大，请只保留本周的明细表。');
  const wanted = name => Boolean(window.Weekly.excelSheetName(name));
  const finite = n => Number.isFinite(n) ? n : invalid();
  const fromList = (list, index) =>
    Number.isInteger(index) && index >= 0 && index < list.length ? list[index] : invalid();

  // Preserve blank rows and cells, so spreadsheet row references stay exact.
  function matrix() {
    const rows = [];
    let width = 0;
    return {
      put(row, col, value) {
        if (!(row >= 0 && col >= 0 && Number.isInteger(row) && Number.isInteger(col))) invalid();
        if (row >= 50000 || col >= 256) tooLarge();
        const cells = rows[row] || (rows[row] = []);
        if (Object.hasOwn(cells, col)) invalid();
        cells[col] = value;
        width = Math.max(width, col + 1);
        if (width * rows.length > 2000000) tooLarge();
      },
      finish() {
        return Array.from({length: rows.length}, (_, r) =>
          Array.from({length: width}, (_, c) => rows[r]?.[c] ?? null));
      }
    };
  }

  // XML is treated strictly as data. Read only the workbook, shared strings
  // and referenced detail worksheets. Ignore drawing, chart and summary parts.
  const descendants = (node, tag) => Array.from(node.getElementsByTagNameNS('*', tag));
  const child = (node, tag) => Array.from(node.children).find(el => el.localName === tag);
  function stringsOf(node) {
    if (!node) return null;
    return Array.from(node.children, el => {
      if (el.localName === 't') return el.textContent;
      if (el.localName === 'r') return child(el, 't')?.textContent ?? '';
      return '';
    }).join('').replace(/_x([0-9a-f]{4})_/gi, (_, value) => String.fromCharCode(parseInt(value, 16)));
  }
  function xmlValue(cell, shared) {
    const type = cell.getAttribute('t') || 'n';
    const text = child(cell, 'v')?.textContent;
    if (type === 'e') formulaError();
    if (type === 'inlineStr') return stringsOf(child(cell, 'is'));
    if (text === undefined || text === '') {
      if (child(cell, 'f') && type !== 'str') formulaError();
      return null;
    }
    if (type === 's') return fromList(shared, Number(text));
    if (type === 'str') return text;
    if (type === 'n') return finite(Number(text));
    if (type === 'b') return text === '1' ? true : text === '0' ? false : invalid();
    if (type === 'd') {
      const stamp = /T/.test(text) && !/(Z|[+-]\d\d:\d\d)$/i.test(text) ? text + 'Z' : text;
      return finite(Date.parse(stamp) / 86400000 + 25569);
    }
    invalid();
  }
  async function readXmlBook(bytes) {
    if (!window.JSZip) fail('缺少 Excel 读取组件，请检查 JSZip 是否已加载。');
    let zip;
    try { zip = await window.JSZip.loadAsync(bytes); } catch { invalid(); }
    let total = 0;
    async function xml(path) {
      const part = zip.file(path);
      if (!part) invalid();
      const size = part._data?.uncompressedSize;
      if (!Number.isSafeInteger(size) || size < 0 || size > 24*MiB || (total += size) > 48*MiB) tooLarge();
      const body = await part.async('string');
      if (/<!DOCTYPE|<!ENTITY/i.test(body)) invalid();
      const doc = new DOMParser().parseFromString(body, 'application/xml');
      if (descendants(doc, 'parsererror').length) invalid();
      return doc.documentElement;
    }
    const book = await xml('xl/workbook.xml');
    if (['1','true'].includes(child(book,'workbookPr')?.getAttribute('date1904')?.toLowerCase())) date1904();
    const rels = await xml('xl/_rels/workbook.xml.rels');
    const targets = new Map();
    for (const rel of descendants(rels, 'Relationship')) {
      if (rel.getAttribute('TargetMode') === 'External') continue;
      const to = rel.getAttribute('Target') || '';
      targets.set(rel.getAttribute('Id'), to.startsWith('/') ? to.slice(1) : 'xl/' + to.replace(/^\.\//,''));
    }
    const strings = zip.file('xl/sharedStrings.xml')
      ? descendants(await xml('xl/sharedStrings.xml'), 'si').map(stringsOf) : [];
    const output = Object.create(null);
    for (const entry of descendants(book, 'sheet')) {
      const name = entry.getAttribute('name') || '';
      if (!wanted(name)) continue;
      const relId = Array.from(entry.attributes).find(a => a.localName === 'id')?.value;
      const path = targets.get(relId);
      if (!path?.startsWith('xl/worksheets/') || Object.hasOwn(output, name)) invalid();
      const data = child(await xml(path), 'sheetData');
      if (!data) invalid();
      const sheet = matrix();
      let nextRow = 1;
      for (const row of data.children) {
        if (row.localName !== 'row') continue;
        const n = Number(row.getAttribute('r') || nextRow);
        if (!Number.isSafeInteger(n) || n < nextRow) invalid();
        nextRow = n + 1;
        let col = 0;
        for (const cell of row.children) {
          if (cell.localName !== 'c') continue;
          const ref = cell.getAttribute('r');
          if (ref) {
            const m = /^([A-Z]{1,3})([1-9]\d*)$/.exec(ref);
            if (!m || Number(m[2]) !== n) invalid();
            col = 0;
            for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64;
            col--;
          }
          const val = xmlValue(cell, strings);
          if (val !== null) sheet.put(n - 1, col, val);
          col++;
        }
      }
      output[name] = sheet.finish();
    }
    return output;
  }

  const view = b => new DataView(b.buffer, b.byteOffset, b.byteLength);
  const u16 = (b, p=0) => view(b).getUint16(p, true);
  const u32 = (b, p=0) => view(b).getUint32(p, true);
  const utf16 = new TextDecoder('utf-16le', {fatal:true, ignoreBOM:true});
  function chars(bytes, wide) {
    if (wide) return utf16.decode(bytes);
    // BIFF compressed Unicode uses code points U+0000 through U+00FF.
    return String.fromCharCode(...bytes);
  }
  function workbookStream(b) {
    const sectorSize = 2 ** u16(b,30);
    const count = b.length / sectorSize - 1;
    if (![512,4096].includes(sectorSize) || u16(b,28) !== 0xfffe || !Number.isInteger(count)) invalid();
    function sector(index) {
      if (!(index >= 0 && index < count)) invalid();
      return b.subarray((index + 1)*sectorSize, (index + 2)*sectorSize);
    }
    const fatCount = u32(b,44), difCount = u32(b,72);
    if (!fatCount || fatCount > 1+Math.ceil(count*4/sectorSize) || difCount > count) invalid();
    const fatSectors = [];
    const collect = (bytes, end) => {
      for (let p=0; p<end && fatSectors.length<fatCount; p+=4) fatSectors.push(u32(bytes,p));
    };
    collect(b.subarray(76,512),436);
    let dif = u32(b,68);
    for (let j=0; j<difCount; j++) {
      const block = sector(dif);
      collect(block, sectorSize-4);
      dif = u32(block, sectorSize-4);
    }
    if (fatSectors.length !== fatCount || new Set(fatSectors).size !== fatCount) invalid();
    const fat = [];
    for (const id of fatSectors) {
      const block = sector(id);
      for (let p=0; p<sectorSize; p+=4) fat.push(u32(block,p));
    }
    function chain(id, length) {
      const chunks = [], seen = new Set();
      while (id !== 0xfffffffe) {
        if (seen.has(id)) invalid();
        seen.add(id);
        chunks.push(sector(id));
        id = fat[id];
      }
      if (length !== undefined && Math.ceil(length/sectorSize) !== chunks.length) invalid();
      const data = new Uint8Array(chunks.length * sectorSize);
      chunks.forEach((block, j) => data.set(block, j*sectorSize));
      return data.subarray(0, length);
    }
    const directory = chain(u32(b,48));
    let stream;
    for (let p=0; p+128<=directory.length; p+=128) {
      if (directory[p+66] !== 2) continue;
      const size = u16(directory,p+64);
      if (size<2 || size>64 || size%2) invalid();
      const name = utf16.decode(directory.subarray(p,p+size-2));
      if (name === 'EncryptedPackage' || name === 'EncryptionInfo') encrypted();
      if (name === 'Workbook' || name === 'Book') {
        if (stream) invalid();
        const len = u32(directory,p+120);
        if (len < 4096) invalid(); // Unusual mini-stream workbooks: request standard XLSX.
        stream = chain(u32(directory,p+116),len);
      }
    }
    return stream || invalid();
  }

  function* records(book, pos, type) {
    if (u16(book,pos)!==0x809 || u16(book,pos+4)!==0x600 || u16(book,pos+6)!==type) invalid();
    while (pos+4 <= book.length) {
      const code = u16(book,pos), size = u16(book,pos+2);
      pos += 4;
      if (pos+size > book.length) invalid();
      if (code === 0x0a) return;
      if (code === 0x2f) encrypted();
      yield [code,book.subarray(pos,pos+size)];
      pos += size;
    }
    invalid();
  }

  // The SST can span many CONTINUE records. At a split inside the character
  // data only, the continuation starts with another character-width flag.
  function readStrings(chunks, table = true) {
    const count = table ? u32(chunks[0],4) : 1;
    if (count > 500000) tooLarge();
    let block = 0, off = table ? 8 : 0;
    const current = () => fromList(chunks, block);
    const advance = () => { block++; off = 0; if (!current().length) invalid(); };
    function take(size) {
      if (off === current().length) advance();
      if (off+size > current().length) invalid();
      off += size;
      return current().subarray(off-size,off);
    }
    const result = [];
    for (let j=0; j<count; j++) {
      let n = u16(take(2));
      const flags = take(1)[0];
      const runs = flags & 8 ? u16(take(2)) : 0;
      const extra = flags & 4 ? u32(take(4)) : 0;
      let wide = flags & 1, text = '';
      while (n) {
        if (off === current().length) { advance(); wide = take(1)[0] & 1; }
        const part = Math.min(n, Math.floor((current().length-off)/(wide+1)));
        if (!part) invalid();
        text += chars(take(part*(wide+1)), wide);
        n -= part;
      }
      for (let skip=runs*4+extra; skip>0;) {
        if (off===current().length) advance();
        const part = Math.min(skip, current().length-off);
        off += part;
        skip -= part;
      }
      result.push(text);
    }
    return result;
  }
  function rk(value) {
    let n;
    if (value & 2) n = value >> 2;
    else {
      const d = new DataView(new ArrayBuffer(8));
      d.setUint32(4, value & 0xfffffffc, true);
      n = finite(d.getFloat64(0, true));
    }
    return value & 1 ? n/100 : n;
  }
  function binarySheet(book, pos, strings) {
    const sheet = matrix();
    let pending = null;
    for (const [code, v] of records(book,pos,0x10)) {
      if (code === 0x207) {
        if (!pending) invalid();
        sheet.put(...pending,readStrings([v],false)[0]);
        pending = null;
        continue;
      }
      if (![0xfd,0x204,0x27e,0x203,0xbd,0x205,6,0xd6].includes(code)) continue;
      if (pending || v.length < 6) invalid();
      const r=u16(v), c=u16(v,2);
      switch (code) {
        case 0xfd: sheet.put(r,c,fromList(strings,u32(v,6))); break;
        case 0x204:
        case 0xd6: sheet.put(r,c,readStrings([v.subarray(6)],false)[0]); break;
        case 0x27e: sheet.put(r,c,rk(u32(v,6))); break;
        case 0xbd: {
          const end = u16(v,v.length-2);
          if (end<c || v.length!==6+6*(end-c+1)) invalid();
          for (let col=c; col<=end; col++) sheet.put(r,col,rk(u32(v,6+6*(col-c))));
          break;
        }
        case 0x205:
          if (v.length<8 || v[7]) formulaError();
          sheet.put(r,c,!!v[6]);
          break;
        case 6:
          if (u16(v,12) === 0xffff) {
            if (v[6]===0) pending = [r,c];
            else if (v[6]===1) sheet.put(r,c,!!v[8]);
            else if (v[6]!==3) formulaError();
            break;
          }
          // A formula with a numeric cached value has the same value slot as NUMBER.
          // fall through
        case 0x203: sheet.put(r,c,finite(view(v).getFloat64(6,true))); break;
      }
    }
    if (pending) formulaError();
    return sheet.finish();
  }
  function readBinaryBook(bytes) {
    const book = workbookStream(bytes);
    const names = new Map(), chunks = [];
    let collecting = false;
    for (const [code, v] of records(book,0,5)) {
      if (code===0xfc) {
        if (chunks.length) invalid();
        collecting=true;
        chunks.push(v);
      } else if (collecting && code===0x3c) chunks.push(v);
      else collecting=false;
      if (code===0x22 && u16(v)) date1904();
      if (code===0x85 && v[5]===0) {
        const wide = v[7] & 1;
        if (v.length<8+v[6]*(wide+1)) invalid();
        const name = chars(v.subarray(8,8+v[6]*(wide+1)),wide);
        if (names.has(name)) invalid();
        if (wanted(name)) names.set(name,u32(v));
      }
    }
    const strings = chunks.length ? readStrings(chunks) : [];
    const output = Object.create(null);
    for (const [name, pos] of names) output[name] = binarySheet(book,pos,strings);
    return output;
  }
  window.readWeeklyBook = async function readWeeklyBook(buffer) {
    const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    if (bytes.length > 24*MiB) tooLarge();
    if (bytes.length < 8) invalid();
    let result;
    try {
      if (u32(bytes) === 0x04034b50) result = await readXmlBook(bytes);
      else if (u32(bytes) === 0xe011cfd0 && u32(bytes,4) === 0xe11ab1a1) result = readBinaryBook(bytes);
      else fail('无法识别 Excel 文件格式。若文件受公司加密保护，请按公司流程取得可读取的副本后再选择。');
    } catch (err) {
      if (err instanceof RangeError || err instanceof TypeError) invalid();
      throw err;
    }
    if (!Object.keys(result).length) fail('未找到「库存明细」（或「可发货订单」）和「辅料未提供」，请检查工作表名称。');
    return result;
  };
})();
