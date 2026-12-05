/* Weekly report OOXML adapter. Load a self-hosted JSZip 3.10.x before use.
 * Inputs are user-selected ArrayBuffers. No network, storage, or template assets.
 * inspectTemplate(bytes) -> {station, compressor_ids}
 * importPrevious(bytes, filename) -> legacy carry-forward fields + provenance
 * exportDocx(templateBytes, formData) -> {blob, filename}; use the approved WPS master.
 */
(() => {
  'use strict';

  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const C = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const XML = 'http://www.w3.org/XML/1998/namespace';
  const MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  const MAIN = 'word/document.xml';
  const TYPES = '[Content_Types].xml';
  const MB = 1024 * 1024;
  const MAX_FILE = 25 * MB;
  const MAX_XML = 8 * MB;
  const MAX_IMAGE = 15 * MB;
  const badZip = 'DOCX ZIP 无效、损坏或超出大小限制';
  const badLayout = '所选 DOCX 不符合周报的 13 张固定表格结构';
  const risky = /macroenabled|vbaproject|vbadata|activex|oleobject|altchunk|afchunk|externallink|attachedtemplate|embeddings|digital-signature|_xmlsignatures/i;
  const rowsRequired = [5, 8, 2, 4, 6, 2, 2, 6, 5, 2, 2, 2, 2];
  const genericUnits = ['机组01', '机组02', '机组03'];
  const children = (node, ns, name) => Array.from(node?.children || []).filter(el => el.namespaceURI === ns && el.localName === name);
  const all = (node, ns, name) => Array.from(node.getElementsByTagNameNS(ns, name));
  const wc = (node, name) => children(node, W, name);
  const one = (node, name) => wc(node, name)[0];
  const wordAttr = (node, name) => node?.getAttributeNS(W, name);
  const requireThat = (condition, message) => { if (!condition) throw new Error(message); };

  // Bound the ZIP directory before giving the archive to the ZIP library. No ZIP64,
  // split/encrypted archives, ambiguous filenames or oversized expanded packages.
  function zipDirectory(bytes) {
    requireThat(bytes instanceof ArrayBuffer && bytes.byteLength >= 22 && bytes.byteLength <= MAX_FILE, badZip);
    const view = new DataView(bytes);
    const u16 = pos => view.getUint16(pos, true);
    const u32 = pos => view.getUint32(pos, true);
    let end = bytes.byteLength - 22;
    while (end >= Math.max(0, bytes.byteLength - 65557) && (u32(end) !== 0x06054b50 || end + 22 + u16(end + 20) !== bytes.byteLength)) end--;
    requireThat(end >= Math.max(0, bytes.byteLength - 65557) && u16(end + 4) === 0 && u16(end + 6) === 0, badZip);
    const count = u16(end + 10);
    let pos = u32(end + 16);
    requireThat(pos + u32(end + 12) === end && count > 0 && count <= 512 && u16(end + 8) === count && u32(0) === 0x04034b50, badZip);
    const names = new Set();
    const entries = new Map();
    let total = 0;
    for (let i = 0; i < count; i++) {
      requireThat(pos + 46 <= end && u32(pos) === 0x02014b50, badZip);
      const flags = u16(pos + 8), method = u16(pos + 10), compressed = u32(pos + 20), size = u32(pos + 24);
      const length = u16(pos + 28), next = pos + 46 + length + u16(pos + 30) + u16(pos + 32);
      const offset = u32(pos + 42), central = u32(end + 16);
      requireThat(next <= end && !(flags & 0x2041) && (method === 0 || method === 8) && u16(pos + 34) === 0 &&
        (method !== 0 || size === compressed) && offset + 30 <= central && u32(offset) === 0x04034b50 &&
        u16(offset + 6) === flags && u16(offset + 8) === method && u16(offset + 26) === length &&
        offset + 30 + length + u16(offset + 28) + compressed <= central && length <= 256, badZip);
      const nameBytes = new Uint8Array(bytes, pos + 46, length);
      requireThat(nameBytes.every((byte, ix) => byte === view.getUint8(offset + 30 + ix)), badZip);
      const name = String.fromCharCode(...nameBytes);
      requireThat(/^[A-Za-z0-9_./\[\]-]+$/.test(name) && !name.replace(/\/$/, '').split('/').some(part => !part || part === '.' || part === '..') &&
        !names.has(name.toLowerCase()) && (!name.endsWith('/') || size === 0), badZip);
      requireThat(!risky.test(name), '不支持含宏、嵌入对象或数字签名的 Word 文件');
      names.add(name.toLowerCase());
      total += size;
      requireThat(total <= 96 * MB && size <= (/\.(xml|rels)$/i.test(name) ? MAX_XML : MAX_FILE), badZip);
      if (!name.endsWith('/')) entries.set(name, size);
      pos = next;
    }
    requireThat(pos === end && entries.has(MAIN) && entries.has(TYPES) && entries.has('_rels/.rels'), '所选文件不是受支持的 DOCX');
    return entries;
  }

  function readPart(zip, name, size) {
    // Cap actual inflation, not just the untrusted size in the central directory.
    return new Promise((resolve, reject) => {
      const output = new Uint8Array(size);
      let used = 0;
      const stream = zip.file(name).internalStream('uint8array');
      stream.on('data', chunk => {
        if (used + chunk.length > size) {
          stream.pause(); reject(new Error(badZip)); return;
        }
        output.set(chunk, used); used += chunk.length;
      }).on('error', () => reject(new Error(badZip))).on('end', () => {
        if (used === size) resolve(output);
        else reject(new Error(badZip));
      }).resume();
    });
  }

  function parseXml(bytes, ns, name) {
    let source;
    try {
      const encoding = bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le' : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8';
      source = new TextDecoder(encoding, {fatal: true}).decode(bytes);
    } catch { throw new Error('DOCX 内部 XML 编码无效'); }
    requireThat(!/<!\s*(DOCTYPE|ENTITY)\b/i.test(source), 'DOCX 内部 XML 不允许 DTD 或实体声明');
    const doc = new DOMParser().parseFromString(source, 'application/xml');
    requireThat(!doc.getElementsByTagNameNS('*', 'parsererror').length && doc.documentElement.namespaceURI === ns && doc.documentElement.localName === name, 'DOCX 内部 XML 格式不正确');
    return doc;
  }

  function relSource(path) {
    if (path === '_rels/.rels') return '';
    const match = /^(.*\/)?_rels\/([^/]+)\.rels$/.exec(path);
    requireThat(match, 'DOCX 内部关系表无效');
    return (match[1] || '') + match[2];
  }

  function relTarget(source, uri) {
    requireThat(uri && /^\/?(?:[A-Za-z0-9_./\[\]-]+)$/.test(uri), 'DOCX 存在无效或外部关系');
    const pieces = uri.startsWith('/') ? [] : source.split('/').slice(0, -1);
    for (const part of uri.replace(/^\//, '').split('/')) {
      if (part === '.') continue;
      if (part === '..') { requireThat(pieces.length, 'DOCX 内部关系路径无效'); pieces.pop(); }
      else { requireThat(part, 'DOCX 内部关系路径无效'); pieces.push(part); }
    }
    return pieces.join('/');
  }

  async function openPackage(bytes) {
    const entries = zipDirectory(bytes);
    requireThat(typeof window.JSZip?.loadAsync === 'function', '缺少本地 JSZip，无法读取 Word');
    let zip;
    try { zip = await window.JSZip.loadAsync(bytes); } catch { throw new Error(badZip); }
    for (const name of entries.keys()) requireThat(zip.file(name)?.unsafeOriginalName === name, badZip);
    const readXml = async (path, ns, name) => parseXml(await readPart(zip, path, entries.get(path)), ns, name);
    const types = await readXml(TYPES, C, 'Types');
    const declarations = Array.from(types.documentElement.children);
    requireThat(declarations.some(el => el.getAttribute('PartName') === `/${MAIN}` && el.getAttribute('ContentType') === `${MIME}.main+xml`) &&
      !declarations.some(el => risky.test(el.getAttribute('ContentType') || '')), '所选文件不是普通无宏 DOCX');
    const relationships = new Map();
    for (const path of entries.keys()) {
      if (!path.endsWith('.rels')) continue;
      const source = relSource(path);
      requireThat(!source || entries.has(source), 'DOCX 内部关系来源缺失');
      const xml = await readXml(path, P, 'Relationships');
      const links = new Map();
      for (const el of children(xml.documentElement, P, 'Relationship')) {
        const mode = el.getAttribute('TargetMode');
        requireThat(!mode || mode === 'Internal', '不支持含外部链接的 Word 文件');
        const type = el.getAttribute('Type') || '';
        const id = el.getAttribute('Id');
        const target = relTarget(source, el.getAttribute('Target'));
        requireThat(id && !links.has(id) && type && !risky.test(type) && entries.has(target), 'DOCX 内部关系无效、缺失或不受支持');
        links.set(id, {el, type, target});
      }
      relationships.set(source, {path, xml, links});
    }
    requireThat(Array.from(relationships.get('')?.links.values() || []).some(link => link.type === `${R}/officeDocument` && link.target === MAIN), 'DOCX 正文关系缺失');
    const doc = await readXml(MAIN, W, 'document');
    requireThat(!['altChunk', 'object', 'subDoc', 'control'].some(name => all(doc, W, name).length), '不支持含嵌入对象的 Word 文件');
    const body = one(doc.documentElement, 'body');
    requireThat(body, badLayout);
    return {zip, doc, body, types, relationships};
  }

  function paragraphText(paragraph) {
    const text = [];
    const walk = node => {
      if (node.namespaceURI === W) {
        if (['drawing', 'pict', 'del', 'moveFrom', 'pPr', 'rPr', 'txbxContent'].includes(node.localName)) return;
        if (node.localName === 't') { text.push(node.textContent); return; }
        if (node.localName === 'tab' || node.localName === 'ptab') { text.push('\t'); return; }
        if (node.localName === 'cr' || (node.localName === 'br' && !['page', 'column'].includes(wordAttr(node, 'type')))) { text.push('\n'); return; }
        if (node.localName === 'noBreakHyphen') { text.push('\u2011'); return; }
        if (node.localName === 'softHyphen') { text.push('\u00ad'); return; }
      }
      for (const element of node.children) walk(element);
    };
    walk(paragraph);
    return text.join('');
  }

  function tableGrid(table) {
    const integer = (el, fallback, min) => {
      const val = el ? Number(wordAttr(el, 'val')) : fallback;
      requireThat(Number.isInteger(val) && val >= min && val <= 64, badLayout);
      return val;
    };
    let prior = [];
    return wc(table, 'tr').map(row => {
      const cells = [], merged = [];
      let col = integer(one(one(row, 'trPr'), 'gridBefore'), 0, 0);
      for (const cell of wc(row, 'tc')) {
        const props = one(cell, 'tcPr');
        const span = integer(one(props, 'gridSpan'), 1, 1);
        const merge = one(props, 'vMerge');
        requireThat(col + span <= 64, badLayout);
        for (let i = 0; i < span; i++, col++) {
          const anchor = merge && wordAttr(merge, 'val') !== 'restart' ? prior[col] : cell;
          requireThat(anchor, badLayout);
          cells[col] = anchor;
          if (merge) merged[col] = anchor;
        }
      }
      prior = merged;
      return cells;
    });
  }

  const validCompressorIds = ids => Array.isArray(ids) && ids.length === 3 &&
    ids.every(unit => typeof unit === 'string' && /^[\p{L}\p{N}_ -]{1,32}$/u.test(unit) && unit === unit.trim()) && new Set(ids).size === 3;

  function reportLayout(body, exact = false) {
    const tables = wc(body, 'tbl');
    requireThat(tables.length >= 13 && (!exact || tables.length === 13), badLayout);
    const grid = tables.slice(0, 13).map(tableGrid);
    requireThat(rowsRequired.every((count, i) => exact ? grid[i].length === count || (i === 4 && grid[i].length === count + 1) : grid[i].length >= count), badLayout);
    const cell = (t, r, c) => { const el = grid[t]?.[r]?.[c]; requireThat(el, badLayout); return el; };
    const text = (t, r, c) => wc(cell(t, r, c), 'p').map(paragraphText).join('\n').trim();
    requireThat(/空压机/.test(text(6, 0, 1)) && /可用率|完好率/.test(text(10, 0, 2)) && /本周.*工作/.test(text(11, 0, 1)) && /下周.*工作/.test(text(12, 0, 1)), badLayout);
    const compressors = [2, 3, 4].map(r => text(0, r, 1));
    const generators = [2, 3, 4, 5].map(r => text(7, r, 0));
    requireThat(validCompressorIds(compressors) &&
      generators.slice(0, 3).every((unit, i) => new RegExp(`^${i + 1}[#＃].*发电机`).test(unit)) && /柴油发电机/.test(generators[3]), badLayout);
    const drainOffset = grid[4].length - rowsRequired[4];
    if (exact) requireThat(/^全线排污量统计/.test(text(4, 2 + drainOffset, 0)) && /本周/.test(text(4, 3 + drainOffset, 2)) && (!drainOffset || text(4, 2, 0) === '2'), badLayout);
    return {cell, text, compressors, generators, drainOffset, station: stationName(text(0, 2, 0))};
  }

  const stationName = raw => typeof raw === 'string' ? raw.trim().replace(/(?:\s*站)+$/u, '').trim() : '';

  const decimal = '-?(?:\\d+(?:\\.\\d+)?|\\.\\d+)';
  const numberIn = (text, fallback = 0) => {
    const match = text.match(new RegExp(decimal));
    return match && Number.isFinite(+match[0]) ? +match[0] : fallback;
  };
  const airReading = (text, unit) => text.match(new RegExp(`空压机\\s*${unit}\\s*机\\s*累计运行\\s*(${decimal})\\s*小时`, 'i'))?.[1] || '';

  async function importFingerprint(bytes, name) {
    requireThat(window.crypto?.subtle, '此浏览器环境不支持本地文件指纹；请通过 HTTPS 或 localhost 打开网页');
    const digest = await window.crypto.subtle.digest('SHA-256', bytes);
    return {filename: name, sha256: Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join(''), imported_at: new Date().toISOString()};
  }

  async function importPrevious(bytes, filename) {
    const name = typeof filename === 'string' ? filename.split(/[/\\]/).pop() : '';
    requireThat(/\.docx?$/i.test(name), '请选择 .docx 或 .doc 周报');
    if (/\.doc$/i.test(name)) {
      const result = window.ReportLegacy.importData(bytes);
      result.import_source = await importFingerprint(bytes, name);
      return result;
    }
    const {body} = await openPackage(bytes);
    const {text, compressors, generators, station, drainOffset} = reportLayout(body);
    requireThat(/^总累计$/.test(text(0, 1, 7)) && /距上次故障停机/.test([text(0, 0, 8),text(0, 1, 8)].join('').replace(/\s/g,'')) && /^总计$/.test(text(7, 1, 3)), '无法核对设备累计列标题');
    const reading = text(6, 1, 1);
    const paragraphs = wc(body, 'p').map(paragraphText);
    const grid = wc(body, 'tbl').slice(3, 5).map(tableGrid);
    const optional = (t, r, c) => grid[t - 3][r]?.[c] ? text(t, r, c) : null;
    const read = (t, r, cols) => cols.map(c => optional(t, r, c));
    const leakCols = [4, 5, 6, 7, 8, 9];
    const leakHeader = read(3, 1, leakCols).every((v, i) => v === (i % 2 ? '处理漏点' : '发现漏点'));
    const drainCols = [2, 4, 6, 8];
    const drainHeader = drainOffset <= 1 && /^全线排污量统计/.test(optional(4, 2 + drainOffset, 0)) &&
      read(4, 3 + drainOffset, drainCols).join('|') === '本周|本月|本年|历年';
    const details = window.ReportLegacy.previousAnalysis({
      leakLines: paragraphs, drainLines: paragraphs,
      leakRowTotals: leakHeader ? read(3,2,leakCols) : [],
      leakTotals: leakHeader && optional(3, 3, 0) === '合计' && new Set(leakCols.map(c => grid[0][3]?.[c])).size === 6 ? read(3, 3, leakCols) : [],
      leakDetails: optional(3, 0, 1) === '发现日期' ? [read(3, 2, [1, 2, 3])] : [],
      drainDetails: drainOffset <= 1 && optional(4, 0, 6) === '作业日期' && optional(4, 0, 8) === '作业位置及描述'
        ? Array.from({length: 1 + drainOffset}, (_, i) => read(4, i + 1, drainCols)) : [],
      liquid: drainHeader ? read(4, 4 + drainOffset, drainCols) : [],
      dust: drainHeader ? read(4, 5 + drainOffset, drainCols) : [],
    });
    const hours = v => /^(?:\d+(?:\.\d+)?|\.\d+)$/.test(v) && Number(v) <= Number.MAX_SAFE_INTEGER ? v : '';
    const coverPeriods = paragraphs.map(line=>/^(\d{4}|XXXX)\s*年\s*第\s*(\d+)\s*期$/i.exec(line.normalize('NFKC').trim())).filter(Boolean);
    requireThat(coverPeriods.length === 1, '无法唯一识别往期周报封面期号');
    const previousPeriod = window.ReportDates.sourcePeriod(coverPeriods[0][1],coverPeriods[0][2],paragraphs);
    const result = {
      station, compressor_ids: compressors, period: previousPeriod,
      compressors: compressors.map((unit, i) => {
        const t = col => text(0, i + 2, col);
        return {unit, status: t(2), fault: numberIn(t(4)), plan: numberIn(t(5)), run: numberIn(t(6)), total: hours(t(7)), since_fault: hours(t(8)), reason: t(9)};
      }),
      generators: generators.map((unit, i) => {
        const t = col => text(7, i + 2, col);
        return {unit, status: t(1), week: numberIn(t(2)), total: hours(t(3)), reason: t(4)};
      }),
      air_a: airReading(reading, 'A'), air_b: airReading(reading, 'B'),
      rates: Array.from({length: 6}, (_, i) => numberIn(text(10, 1, i + 2), 100)),
      work_text: text(11, 1, 1), next_work: text(12, 1, 1),
      ...details, import_source: await importFingerprint(bytes, name)
    };
    return result;
  }

  const leakKeys = ['leak_week_found', 'leak_week_done', 'leak_month_found', 'leak_month_done', 'leak_year_found', 'leak_year_done'];
  const value = (record, key, fallback = '') => record?.[key] ?? fallback;
  const rounded = val => {
    // Round magnitude in decimal, avoiding Math.round(-x.5) and binary ties.
    const str = typeof val === 'number' && Number.isFinite(val) && Math.abs(val) < 0.5 ? '0' : String(val).trim();
    const parts = /^(-?)(\d*)(?:\.(\d+))?$/.exec(str);
    if (!parts || !(parts[2] || parts[3])) {
      if (typeof val === 'number') {
        requireThat(Number.isFinite(val) && Number.isSafeInteger(val), '数字无效或超出范围');
        return BigInt(val).toString();
      }
      return val;
    }
    const abs = BigInt(parts[2] || '0') + (parts[3]?.[0] >= '5' ? 1n : 0n);
    return parts[1] && abs ? `-${abs}` : String(abs);
  };
  function stopDate(raw) {
    const s=String(raw??'').trim(); if(!s)return '';
    const m=/^(\d{4})([./-])(\d{1,2})\2(\d{1,2})$/.exec(s);
    if(!m)return '';
    const iso=`${m[1]}-${m[3].padStart(2,'0')}-${m[4].padStart(2,'0')}`;
    const date=new Date(iso+'T00:00:00Z');
    return Number.isFinite(+date)&&date.toISOString().slice(0,10)===iso?iso.replaceAll('-','.') : '';
  }
  const drainMeasure=(raw,prefix,unit)=>String(raw??'').trim()===''?'':`${prefix}${rounded(raw)} ${unit}`;
  const magnitude = (record, key, fallback = 0) => rounded(value(record, key, fallback));
  function temperature(high, low) {
    const values = [high, low].map(v => String(v ?? '').trim());
    const invalid = values.some(v => v && (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(v) || !Number.isFinite(Number(v))));
    const error = invalid ? '地温最高值和最低值须填写有效十进制数字（或留空）' : values.every(Boolean) && Number(values[0]) < Number(values[1]) ? '地温最高值必须大于或等于最低值' : '';
    return {error, text: `本周地温检测的最高值：${values[0]}℃\n本周地温检测的最低值：${values[1]}℃`};
  }
  function airHours(previous, current, offset, roundedBaseline = false) {
    const read = v => String(v ?? '').trim() === '' ? null : Number(v);
    const prior = read(previous), measured = read(current);
    const roundedOverlap = roundedBaseline && Number.isInteger(prior) && measured !== null && measured >= 0 && measured < prior && Math.round(measured) === prior;
    const error = [prior, measured, offset].some(v => v !== null && (!Number.isFinite(v) || v < 0)) ? '空压机读数和补时必须为非负数字' : prior !== null && measured !== null && measured < prior && !roundedOverlap ? '空压机当前读数低于上次累计，请核对读数或确认仪表是否更换' : '';
    const total = !error && measured !== null ? measured + offset : null;
    return {error, note: roundedOverlap ? '上期 Word 累计为取整值，无法准确计算本期新增；可填入实际的上期读数' : '', added: total !== null && prior !== null && !roundedOverlap ? total - prior : null, total};
  }
  const dieselHours = raw => String(raw??'').trim()===''?'':String(Math.round(Number(raw)*10)/10);
  function checkHours(values, mode) {
    const invalid = [], parsed = [];
    for (const [i, val] of values.entries()) {
      const text = String(val ?? '').trim();
      if (!text) continue;
      if (!/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(text) || text.length > 40 || Number(text) > Number.MAX_SAFE_INTEGER) {
        invalid.push(i + 1); continue;
      }
      const [whole, fraction = ''] = text.split('.');
      parsed.push({i, whole, fraction, integer: BigInt(rounded(fraction ? text : whole))});
    }
    const digits = Math.max(0, ...parsed.map(x => x.fraction.length));
    const scale = 10n ** BigInt(digits), cap = 170n * scale;
    const scaled = x => BigInt(x.whole + x.fraction.padEnd(digits, '0'));
    const total = parsed.reduce((sum, x) => sum + scaled(x), 0n);
    const wordTenths = parsed.reduce((sum,x)=>sum+(mode==='generator'&&x.i===3?BigInt(Math.round(Number(`${x.whole}.${x.fraction}`)*10)):x.integer*10n),0n);
    const wordTotal = wordTenths/10n + (wordTenths%10n?'.'+wordTenths%10n:'');
    const display = `${total / scale}${digits ? '.' + String(total % scale).padStart(digits, '0').replace(/0+$/, '') : ''}`.replace(/\.$/, '');
    let error = '';
    if (invalid.length) error = `第 ${invalid.join('、')} 项时长必须是非负十进制数字（或留空）`;
    else if (mode === 'compressor') {
      const over = parsed.filter(x => scaled(x) > cap).map(x => x.i + 1);
      if (over.length) error = `第 ${over.join('、')} 台压缩机本周运行时间超过 170 h`;
    } else if (mode === 'generator') {
      if (total > cap) error = `发电机原始时长合计 ${display} h，超过 170 h`;
      else if (wordTenths > 1700n) error = `发电机 Word 逐行取整后合计 ${wordTotal} h，超过 170 h；请核对读数`;
    }
    return {error, total: display, wordTotal: String(wordTotal)};
  }
  const xmlText = val => String(val ?? '').replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/gu, '\ufffd');
  const wordElement = (node, name) => node.ownerDocument.createElementNS(W, `w:${name}`);

  function setParagraph(paragraph, value) {
    const source = xmlText(value);
    const runs = wc(paragraph, 'r');
    const clear = new Set(['t', 'tab', 'ptab', 'br', 'cr', 'softHyphen', 'noBreakHyphen']);
    let run = runs.find(el => Array.from(el.children).some(item => item.namespaceURI === W && clear.has(item.localName))) || runs[0];
    if (!run) { run = wordElement(paragraph, 'r'); paragraph.append(run); }
    for (const el of Array.from(paragraph.children)) {
      // Hyperlinks and field wrappers are not variable text in the approved master.
      // Fail rather than leave stale dynamic or hidden text in an edited field.
      requireThat(!(el.namespaceURI === W && ['hyperlink', 'fldSimple', 'sdt', 'ins', 'del', 'moveTo', 'moveFrom', 'customXml'].includes(el.localName)), '模板的可填写位置含字段或修订，请使用原版母版');
    }
    for (const el of runs.flatMap(r => Array.from(r.children))) {
      if (el.namespaceURI === W && clear.has(el.localName) && !(el.localName === 'br' && ['page', 'column'].includes(wordAttr(el, 'type')))) el.remove();
      else requireThat(!(el.namespaceURI === W && ['instrText', 'fldChar', 'delText'].includes(el.localName)), '模板的可填写位置含活动字段');
    }
    const fragment = paragraph.ownerDocument.createDocumentFragment();
    for (const part of source.split(/([\t\n])/)) {
      if (!part) continue;
      const el = wordElement(paragraph, part === '\t' ? 'tab' : part === '\n' ? 'br' : 't');
      if (el.localName === 't') { el.setAttributeNS(XML, 'xml:space', 'preserve'); el.textContent = part; }
      fragment.append(el);
    }
    const runProps = one(run, 'rPr');
    run.insertBefore(fragment, runProps ? runProps.nextSibling : run.firstChild);
  }

  function setCell(cell, value) {
    const lines = xmlText(value).split('\n');
    const paragraphs = wc(cell, 'p');
    const prototype = paragraphs[paragraphs.length - 1];
    while (paragraphs.length < lines.length) {
      const p = wordElement(cell, 'p');
      const pp = one(prototype, 'pPr');
      const runs = wc(prototype, 'r');
      const rp = one(runs.find(run => one(run, 't')) || runs[0], 'rPr');
      if (pp) p.append(pp.cloneNode(true));
      if (rp) { const r = wordElement(cell, 'r'); r.append(rp.cloneNode(true)); p.append(r); }
      cell.append(p); paragraphs.push(p);
    }
    // Clear unused text without dropping the template's paragraph formatting.
    paragraphs.forEach((paragraph, i) => setParagraph(paragraph, lines[i] ?? ''));
  }


  function replaceWhiteShading(body) {
    // Match the official local exporter: clear only the master’s stray white fills.
    const unset = props => {
      const shading = one(props, 'shd');
      if (/^(ffffff|fff)$/i.test(wordAttr(shading, 'fill') || '')) shading.remove();
    };
    wc(body, 'p').forEach(p => unset(one(p, 'pPr')));
    wc(body, 'tbl').forEach(t => wc(t, 'tr').forEach(r => wc(r, 'tc').forEach(c => unset(one(c, 'tcPr')))));
  }

  async function decodeImage(input) {
    let bytes, type;
    if (input instanceof Blob) {
      requireThat(input.size && input.size <= MAX_IMAGE, '附件图片应小于 15 MB');
      type = input.type;
      bytes = new Uint8Array(await input.arrayBuffer());
    } else {
      requireThat(typeof input === 'string' && input.length < MAX_IMAGE * 4 / 3 + 40, '附件图片应小于 15 MB');
      const match = /^data:(image\/(?:png|jpe?g));base64,([A-Za-z0-9+/]+={0,2})$/i.exec(input);
      requireThat(match, '附件图片只支持 JPEG 或 PNG');
      type = match[1];
      try { bytes = Uint8Array.from(atob(match[2]), char => char.charCodeAt(0)); } catch { throw new Error('附件图片编码无效'); }
    }
    requireThat(bytes.length && bytes.length <= MAX_IMAGE, '附件图片应小于 15 MB');
    type = type.toLowerCase().replace('image/jpg', 'image/jpeg');
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let width, height;
    if (type === 'image/png' && bytes.length >= 33 && view.getUint32(0) === 0x89504e47 && view.getUint32(4) === 0x0d0a1a0a && view.getUint32(8) === 13 && view.getUint32(12) === 0x49484452) {
      width = view.getUint32(16); height = view.getUint32(20);
    } else if (type === 'image/jpeg' && bytes[0] === 255 && bytes[1] === 216) {
      for (let offset = 2; offset + 4 <= bytes.length && bytes[offset] === 255;) {
        while (bytes[offset] === 255) offset++;
        const marker = bytes[offset++];
        if (offset + 2 > bytes.length || marker === 0xda || marker === 0xd9) break;
        const length = view.getUint16(offset);
        if (length < 2 || offset + length > bytes.length) break;
        if ([0xc0, 0xc1, 0xc2].includes(marker) && length >= 8) {
          height = view.getUint16(offset + 3); width = view.getUint16(offset + 5); break;
        }
        offset += length;
      }
    }
    requireThat(width && height && width <= 12000 && height <= 12000 && width * height <= 40e6, '附件图片无效或尺寸超限，请选择 JPEG 或 PNG');
    const objectURL = URL.createObjectURL(new Blob([bytes], {type}));
    try {
      const img = new Image();
      img.src = objectURL;
      await img.decode();
      return {bytes, type, width: img.naturalWidth, height: img.naturalHeight};
    } catch { throw new Error('无法解码 JPEG / PNG 附件图片'); }
    finally { URL.revokeObjectURL(objectURL); }
  }

  const serialize = xml => new XMLSerializer().serializeToString(xml);

  function imageBinding(pkg, drawing) {
    const rels = pkg.relationships.get(MAIN);
    const blips = all(drawing, A, 'blip');
    const id = blips[0]?.getAttributeNS(R, 'embed');
    const old = rels?.links.get(id);
    requireThat(blips.length === 1 && old?.type === `${R}/image` && /^word\/media\/[^/]+\.(jpeg|jpg|png)$/i.test(old.target) &&
      Array.from(pkg.relationships.values()).flatMap(item => Array.from(item.links.values())).filter(link => link.target === old.target).length === 1 &&
      all(pkg.doc, '*', '*').filter(el => Array.from(el.attributes).some(attr => attr.namespaceURI === R && attr.value === id)).length === 1,
    '模板附件位置必须是独立的 JPEG / PNG 图片');
    return {rels, old};
  }

  async function replaceImage(pkg, drawing, imageInput, {rels, old}) {
    const root = pkg.types.documentElement;
    const oldOverride = children(root, C, 'Override').find(el => el.getAttribute('PartName') === `/${old.target}`);
    if (imageInput) {
      const image = await decodeImage(imageInput);
      const allowed = image.type === 'image/png' ? /\.png$/i : /\.jpe?g$/i;
      let path = old.target;
      if (!allowed.test(path)) {
        const ext = image.type === 'image/png' ? 'png' : 'jpeg';
        let suffix = 0;
        do { path = `word/media/report-attachment-${++suffix}.${ext}`; } while (pkg.zip.file(path));
      }
      const inline = all(drawing, WP, 'inline')[0];
      const extent = children(inline, WP, 'extent')[0];
      const picture = all(drawing, PIC, 'pic')[0];
      const transform = children(children(picture, PIC, 'spPr')[0], A, 'xfrm')[0];
      const shapeExtent = children(transform, A, 'ext')[0];
      const width = Number(extent?.getAttribute('cx'));
      const height = Math.round(width * image.height / image.width);
      requireThat(inline && shapeExtent && width > 0 && height > 0, '模板附件尺寸无效');
      // Keep the master’s inline drawing, width, paragraph and placement. Fit the new photo's aspect ratio.
      shapeExtent.setAttribute('cx', String(width));
      for (const element of [extent, shapeExtent]) element.setAttribute('cy', String(height));
      for (const el of [...all(drawing, WP, 'docPr'), ...all(drawing, PIC, 'cNvPr')]) {
        el.setAttribute('name', '附件图片'); el.removeAttribute('descr'); el.removeAttribute('title');
      }
      if (oldOverride) oldOverride.remove();
      if (path !== old.target) pkg.zip.remove(old.target);
      const override = pkg.types.createElementNS(C, 'Override');
      override.setAttribute('PartName', `/${path}`);
      override.setAttribute('ContentType', image.type);
      root.append(override);
      old.el.setAttribute('Target', path.slice('word/'.length));
      pkg.zip.file(path, image.bytes);
    } else {
      drawing.remove();
      old.el.remove();
      oldOverride?.remove();
      pkg.zip.remove(old.target);
    }
    pkg.zip.file(rels.path, serialize(rels.xml));
    pkg.zip.file(TYPES, serialize(pkg.types));
  }

  function templateLayout(pkg) {
    const {body} = pkg;
    const layout = reportLayout(body, true);
    const paragraphs = wc(body, 'p');
    const find = (pattern, role) => {
      const matches = paragraphs.filter(p => pattern.test(paragraphText(p).trim()));
      requireThat(matches.length === 1, `模板缺少或重复：${role}。请使用原版 WPS 周报母版`);
      return matches[0];
    };
    const heading = find(/^压缩机组运行情况简析$/, '正文起始标题');
    const cover = find(/^(?:\d{4}|[XＸ]{4})年\s*第\s*(?:\d+|[XＸ]+)\s*期$/, '封面期数');
    const coverDates = find(/^[（(]\s*[\dXＸ]{4}年[\dXＸ]{1,2}月[\dXＸ]{1,2}日\s*[～~—–至-]\s*[\dXＸ]{4}年[\dXＸ]{1,2}月[\dXＸ]{1,2}日\s*[）)]$/, '封面周期');
    const signDate = find(/^[\dXＸ]{4}[-－][\dXＸ]{1,2}[-－][\dXＸ]{1,2}$/, '封面签发日期');
    const sign = find(/^编制[：:].*签发[：:]/, '封面签名');
    requireThat([cover, coverDates, signDate, sign].every(p => paragraphs.indexOf(p) < paragraphs.indexOf(heading)), '封面位置与原版模板不一致');
    const leakSummary = find(/^本周发现漏点/, '检漏小结');
    const drainSummary = find(/^本周.*进行排污作业/, '排污小结');
    const problem = find(/^站场存在的需整改问题/, '遗留问题');
    const imageSlots = paragraphs.flatMap((p, index) => all(p, W, 'drawing').map(drawing => ({index, drawing}))).filter(slot => slot.index > paragraphs.indexOf(problem));
    requireThat(imageSlots.length === 1 && paragraphs[imageSlots[0].index + 1], '模板缺少独立的附件图片占位及说明段落');
    const {index, drawing} = imageSlots[0];
    const binding = imageBinding(pkg, drawing);
    return {...layout, paragraphs, heading, cover, coverDates, signDate, sign, leakSummary, drainSummary, problem, index, drawing, binding};
  }

  async function inspectTemplate(bytes) {
    const {station, compressors} = templateLayout(await openPackage(bytes));
    return {station, compressor_ids: compressors};
  }

  // A station label may span several Word runs. Change only its characters;
  // leave the title's surrounding runs, formatting, and other nodes in place.
  function replaceCoverStation(paragraph, from, to) {
    const runs = wc(paragraph, 'r').flatMap(run => wc(run, 't'));
    let begin = runs.map(run => run.textContent).join('').indexOf(from);
    if (begin < 0) return;
    let left = from.length, insert = to;
    for (const run of runs) {
      const s = run.textContent;
      if (begin >= s.length) { begin -= s.length; continue; }
      const used = Math.min(left, s.length - begin);
      run.textContent = s.slice(0, begin) + insert + s.slice(begin + used);
      run.setAttributeNS(XML, 'xml:space', 'preserve');
      begin = 0; insert = ''; left -= used;
      if (!left) break;
    }
  }

  async function exportDocx(bytes, data) {
    requireThat(data && typeof data === 'object' && !Array.isArray(data), '缺少周报数据');
    for(const period of ['week','month','year','history'])for(const kind of ['liquid','dust']){
      const raw=String(data[`drain_${period}_${kind}`]??'').trim();
      requireThat(!raw || (/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(raw)&&Number(raw)<=Number.MAX_SAFE_INTEGER), '排污量须为非负十进制数字，或留空');
    }
    const period = window.ReportDates.period(data.year, data.issue);
    const {year, issue} = period;
    for (const [records, key, mode] of [[data.compressors,'run','compressor'],[data.generators,'week','generator']]) {
      const check = checkHours((records ?? []).map(row => row?.[key]), mode);
      requireThat(!check.error, check.error);
    }
    const other = [data.air_a,data.air_b,...(data.compressors ?? []).flatMap(row=>[row?.fault,row?.plan,row?.total,row?.since_fault]),...(data.generators ?? []).map(row=>row?.total)];
    requireThat(!checkHours(other).error, '设备累计、停机或距故障时长必须是非负十进制数字（或留空）');
    const readings = [data.compressor_calculation,data.air_calculation,data.generator_calculation].flatMap(rows=>
      (rows ?? []).flatMap(row=>[row.previous_total,row.current_total,row.previous_since_fault]));
    requireThat(!checkHours(readings).error, '累计时间计算栏的原始读数必须是非负十进制数字（或留空）');
    const ground = temperature(data.temp_high, data.temp_low);
    requireThat(!ground.error, ground.error);
    for (const reading of data.air_calculation ?? []) {
      const result = airHours(reading.previous_total, reading.current_total, 0, Boolean(data.import_source));
      requireThat(!result.error, result.error);
    }
    const pkg = await openPackage(bytes);
    const {body} = pkg;
    const {cell, compressors, generators, station: templateStation, paragraphs, heading, cover, coverDates, signDate, sign, leakSummary, drainSummary, problem, index, drawing, binding, drainOffset} = templateLayout(pkg);
    const labels = data.compressor_labels;
    requireThat(labels === undefined || validCompressorIds(labels), '正式导出需要填写三个不同的机组编号，仅支持字母、数字、空格、下划线和连字符');
    const station = labels ? stationName(data.station) : stationName(data.station) || templateStation;
    requireThat(station && station.length <= 50 && !/[\x00-\x1f\x7f<>:"/\\|?*]/.test(station), '站场名称无效');
    const stationLabel = station ? `${station}站` : '';

    if (!drainOffset) replaceWhiteShading(body);
    if (templateStation && station !== templateStation) {
      for (const p of paragraphs.slice(0, paragraphs.indexOf(heading))) {
        if (![cover, coverDates, signDate, sign].includes(p)) replaceCoverStation(p, templateStation, station);
      }
    }
    setParagraph(cover, `${year}年 第${issue}期`);
    setParagraph(coverDates, period.wordLabel);
    const rawDate = String(value(data, 'sign_date', period.end));
    setParagraph(signDate, rawDate.replace(/^(\d{4})-0?(\d{1,2})-0?(\d{1,2})$/, (_, y, m, d) => `${y}-${Number(m)}-${Number(d)}`));
    const signatureGap = paragraphText(sign).match(/([^\S\r\n]+)签发[：:]/)?.[1] || '                                 ';
    setParagraph(sign, `编制：${value(data, 'prepared_by')}${signatureGap}签发：${value(data, 'signed_by')}`);
    // One page boundary only: a manual break plus pageBreakBefore can create a blank second page.
    if (!drainOffset && !paragraphs.slice(paragraphs.indexOf(sign), paragraphs.indexOf(heading)).some(p => all(p, W, 'br').some(br => wordAttr(br, 'type') === 'page') || one(one(p, 'pPr'), 'sectPr'))) {
      let props = one(heading, 'pPr');
      if (!props) { props = wordElement(heading, 'pPr'); heading.prepend(props); }
      let page = one(props, 'pageBreakBefore');
      if (!page) {
        page = wordElement(heading, 'pageBreakBefore');
        const preceding = new Set(['pStyle', 'keepNext', 'keepLines']);
        props.insertBefore(page, Array.from(props.children).find(el => !preceding.has(el.localName)) || null);
      }
      page.setAttributeNS(W, 'w:val', '1');
    }
    setParagraph(leakSummary, `本周发现漏点${magnitude(data, 'leak_found', '')}处，处理完成${magnitude(data, 'leak_done', '')}处，待处理${magnitude(data, 'leak_pending', '')}处。`);
    setParagraph(drainSummary, `本周${stationLabel}进行排污作业${magnitude(data, 'drain_count', '')}次。`);
    setParagraph(problem, value(data, 'legacy_problem'));
    setParagraph(paragraphs[index + 1], value(data, 'image_caption'));

    const put = (t, r, c, val) => setCell(cell(t, r, c), val);
    const row = (t, r, values) => {
      const mapped = new Map();
      values.forEach((val, col) => {
        const el = cell(t, r, col);
        requireThat(!mapped.has(el) || mapped.get(el) === val, '模板合并列与周报字段不匹配');
        mapped.set(el, val);
      });
      mapped.forEach((val, el) => setCell(el, val));
    };
    const unitData = (items, unit) => Array.isArray(items) ? items.find(item => item?.unit === unit) : undefined;
    const compressorInput = Array.isArray(data.compressors) ? data.compressors : [];
    const faultKeys = ['datetime', 'reason', 'result', 'remark'];
    put(3, 0, 8, `${year}年累计`);
    compressors.forEach((unit, i) => {
      const item = unitData(compressorInput, genericUnits[i]) ?? unitData(compressorInput, unit);
      const displayUnit = labels?.[i] ?? unit;
      if (displayUnit !== unit) replaceCoverStation(one(cell(1, i === 2 ? 4 : 0, i === 1 ? 5 : 1), 'p'), unit, displayUnit);
      row(0, i + 2, [station, displayUnit, value(item, 'status', '运行'), '168', magnitude(item, 'fault'), magnitude(item, 'plan'), magnitude(item, 'run', ''), magnitude(item, 'total', ''), magnitude(item, 'since_fault', ''), value(item, 'reason')]);
      const stops = data.normal_stops?.[genericUnits[i]] ?? data.normal_stops?.[unit];
      for (let j = 0; j < 2; j++) ['date', 'stop', 'start', 'reason'].forEach((key, col) => put(1, (i === 2 ? 6 : 2) + j, (i === 1 ? 4 : 0) + col, key==='date'?stopDate(value(stops?.[j],key)):value(stops?.[j], key)));
    });
    const cf = data.compressor_fault;
    const hasFault = faultKeys.some(key => String(value(cf, key)).trim() !== '');
    const faultUnit = value(cf, 'unit');
    const genericRow = genericUnits.indexOf(faultUnit);
    const mappedUnit = labels && genericRow >= 0 ? labels[genericRow] : compressors.includes(faultUnit) ? faultUnit : compressors[genericRow >= 0 ? genericRow : compressorInput.findIndex(item => item?.unit === faultUnit)] ?? faultUnit;
    row(2, 1, hasFault ? [station, mappedUnit, ...faultKeys.map(key => value(cf, key))] : Array(6).fill(''));
    const leak = data.leak_detail;
    const counters = leakKeys.map(key => magnitude(data, key, ''));
    row(3, 2, ['1', value(leak, 'date'), value(leak, 'status'), value(leak, 'result'), ...counters]);
    row(3, 3, [...Array(4).fill('合计'), ...(data.leak_total_override ?? counters)]);
    const drain = data.drain_detail;
    const place = value(drain, 'date') || value(drain, 'description') ? stationLabel : '';
    const merged = [value(drain, 'segment'), place, value(drain, 'date'), value(drain, 'description')];
    row(4, 1, ['1', ...merged.flatMap(val => [val, val])]);
    const second = data.drain_detail2;
    const secondValues = ['segment','date','description'].map(key => value(second,key));
    requireThat(drainOffset || !secondValues.some(Boolean), '所选 Word 母版没有排污明细第 2 行，请选用双行母版或清空第 2 行。');
    if (drainOffset) row(4, 2, ['2', ...[secondValues[0], secondValues[1] || secondValues[2] ? stationLabel : '', ...secondValues.slice(1)].flatMap(val => [val,val])]);
    put(4, 4 + drainOffset, 0, stationLabel);
    ['week', 'month', 'year', 'history'].forEach((key, i) => {
      put(4, 4 + drainOffset, 2 + i * 2, drainMeasure(data[`drain_${key}_liquid`],i?'液体':'','m³'));
      put(4, 5 + drainOffset, 2 + i * 2, drainMeasure(data[`drain_${key}_dust`],i?'粉尘':'','kg'));
    });
    row(5, 1, [stationLabel, value(data, 'coordination')]);
    row(6, 1, [stationLabel, `空压机A机累计运行${magnitude(data, 'air_a', '')}小时；\n空压机B机累计运行${magnitude(data, 'air_b', '')}小时；`]);
    generators.forEach((unit, i) => {
      const canonical = i < 3 ? `${i + 1}#燃气发电机` : '柴油发电机';
      const item = unitData(data.generators, unit) ?? unitData(data.generators, canonical);
      row(7, i + 2, [unit, value(item, 'status', '备用'), ...(i===3?['week','total'].map(key=>dieselHours(value(item,key,''))):[magnitude(item,'week',''),magnitude(item,'total','')]), value(item, 'reason')]);
      row(8, i + 1, [stationLabel, unit, ...faultKeys.map(key => value(data.generator_faults?.[unit] ?? data.generator_faults?.[canonical], key))]);
    });
    row(9, 1, [stationLabel, ground.text]);
    row(10, 1, ['1', stationLabel, ...Array.from({length: 6}, (_, i) => `${rounded(data.rates?.[i] ?? 100)}%`)]);
    row(11, 1, [stationLabel, value(data, 'work_text')]);
    row(12, 1, [stationLabel, value(data, 'next_work')]);
    await replaceImage(pkg, drawing, value(data, 'image_data'), binding);

    pkg.zip.file(MAIN, serialize(pkg.doc));
    // OPC uses file parts only; explicit ZIP directory entries (e.g. word/media/)
    // are unnecessary and some validators mistake them for empty content parts.
    for (const entry of Object.values(pkg.zip.files)) if (entry.dir) delete pkg.zip.files[entry.name];
    const blob = await pkg.zip.generateAsync({type: 'blob', mimeType: MIME, compression: 'DEFLATE'});
    // The optional report number, if printed together with the cover title, comes from the master.
    return {blob, filename: `08020 ${stationLabel}第${issue}期生产运行周报${period.end.replace(/-/g, '')}.docx`};
  }

  window.ReportWord = Object.freeze({inspectTemplate, importPrevious, exportDocx, checkHours, stationName, temperature, airHours, rounded, stopDate, drainMeasure});
})();
