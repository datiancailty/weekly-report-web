/* Browser-only Word 97–2003 binary DOC reader (MS-CFB / MS-DOC).
 * parse(ArrayBuffer | Uint8Array) -> {text, blocks}; text retains Word controls.
 * Blocks split at paragraph and cell markers, not at actual table/row boundaries.
 * A CR immediately before BEL is kept in the cell text; no row is inferred.
 */
(() => {
  'use strict';
  const END = 0xfffffffe, FREE = 0xffffffff;
  const MAX = 32 * 1024 * 1024;
  function requireDoc(condition, message = 'Invalid or truncated legacy DOC') {
    if (!condition) throw new Error(message);
  }
  function reader(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const range = (p, n) => requireDoc(p >= 0 && n >= 0 && p + n <= bytes.length);
    return {
      u16(p) { range(p, 2); return view.getUint16(p, true); },
      u32(p) { range(p, 4); return view.getUint32(p, true); },
      slice(p, n) { range(p, n); return bytes.subarray(p, p + n); }
    };
  }

  function compound(bytes) {
    const h = reader(bytes);
    requireDoc(h.u32(0) === 0xe011cfd0 && h.u32(4) === 0xe11ab1a1,
      'Expected an OLE binary DOC, not DOCX, RTF or HTML');
    const major = h.u16(26), shift = h.u16(30);
    requireDoc(((major === 3 && shift === 9) || (major === 4 && shift === 12)) &&
      h.u16(28) === 0xfffe && h.u16(32) === 6 && h.u32(56) === 4096);
    const size = 2 ** shift, count = bytes.length / size - 1;
    requireDoc(Number.isInteger(count) && count > 0);
    const sector = id => { requireDoc(id < count); return h.slice((id + 1) * size, size); };
    const fatCount = h.u32(44), difCount = h.u32(72);
    requireDoc(fatCount > 0 && fatCount + difCount <= count);
    const fatIds = [], seen = new Set();
    function addFat(id) {
      if (id === FREE) return;
      requireDoc(id < count && !seen.has(id) && fatIds.length < fatCount);
      seen.add(id); fatIds.push(id);
    }
    for (let i = 0; i < 109; i++) addFat(h.u32(76 + i * 4));
    let dif = h.u32(68);
    for (let i = 0; i < difCount; i++) {
      requireDoc(!seen.has(dif));
      const d = reader(sector(dif)); seen.add(dif);
      for (let p = 0; p < size - 4; p += 4) addFat(d.u32(p));
      dif = d.u32(size - 4);
    }
    requireDoc(fatIds.length === fatCount && (!difCount || dif === END));
    const fat = new Uint32Array(count);
    fat.fill(FREE);
    let index = 0;
    for (const id of fatIds) {
      const f = reader(sector(id));
      for (let p = 0; p < size && index < count; p += 4) fat[index++] = f.u32(p);
    }
    requireDoc(index === count);

    function chain(start, length, unit, links, get) {
      const ids = [], visited = new Set();
      const needed = length === null ? links.length : Math.ceil(length / unit);
      requireDoc(needed <= links.length);
      for (let id = start; id !== END; id = links[id]) {
        requireDoc(id < links.length && ids.length < needed && !visited.has(id));
        visited.add(id); ids.push(id);
      }
      requireDoc(length === null || ids.length === needed);
      const result = new Uint8Array(length ?? ids.length * unit);
      ids.forEach((id, i) => result.set(get(id).subarray(0, result.length - i * unit), i * unit));
      return result;
    }
    const regular = (start, length) => chain(start, length, size, fat, sector);
    const dirBytes = regular(h.u32(48), major === 4 ? h.u32(40) * size : null);
    const dir = reader(dirBytes);
    const streamSize = p => {
      requireDoc(major === 3 || dir.u32(p + 124) === 0);
      const length = dir.u32(p + 120);
      requireDoc(length <= bytes.length);
      return length;
    };
    requireDoc(dirBytes[66] === 5);
    const root = dir.u32(76), streams = new Map(), visited = new Set();
    const stack = [root];
    const utf16 = new TextDecoder('utf-16le', {ignoreBOM: true});
    while (stack.length) {
      const id = stack.pop();
      if (id === FREE) continue;
      const p = id * 128;
      requireDoc(p + 128 <= dirBytes.length && !visited.has(id));
      visited.add(id);
      stack.push(dir.u32(p + 68), dir.u32(p + 72));
      if (dirBytes[p + 66] !== 2) continue;
      const n = dir.u16(p + 64);
      requireDoc(n >= 2 && n <= 64 && n % 2 === 0 && dir.u16(p + n - 2) === 0);
      const name = utf16.decode(dir.slice(p, n - 2)).toLowerCase();
      requireDoc(!streams.has(name)); streams.set(name, p);
    }
    let mini, miniFat;
    return name => {
      const p = streams.get(name.toLowerCase());
      requireDoc(p !== undefined, `Missing ${name} stream`);
      const length = streamSize(p), start = dir.u32(p + 116);
      if (!length) return new Uint8Array();
      if (length >= 4096) return regular(start, length);
      if (!mini) {
        mini = reader(regular(dir.u32(116), streamSize(0)));
        const table = regular(h.u32(60), h.u32(64) * size);
        const t = reader(table);
        miniFat = Uint32Array.from({length: table.length / 4}, (_, i) => t.u32(i * 4));
      }
      return chain(start, length, 64, miniFat, id => mini.slice(id * 64, 64));
    };
  }

  // MS-DOC compressed Unicode: special bytes use the Windows-1252 mapping;
  // characters outside that range map directly to the same code point.
  let compressedMap;
  const getCompressedMap = () => compressedMap ??= new TextDecoder('windows-1252').decode(
    Uint8Array.from({length: 32}, (_, i) => i + 0x80));
  function decodeCompressed(bytes) {
    const chunks = [];
    for (let p = 0; p < bytes.length; p += 8192) {
      let chunk = '';
      for (const b of bytes.subarray(p, p + 8192)) {
        chunk += b >= 0x80 && b <= 0x9f ? getCompressedMap()[b - 0x80] : String.fromCharCode(b);
      }
      chunks.push(chunk);
    }
    return chunks.join('');
  }
  function bodyText(stream) {
    const doc = reader(stream('WordDocument'));
    requireDoc(doc.u16(0) === 0xa5ec, 'Unsupported Word binary format');
    const version = doc.u16(2), flags = doc.u16(10);
    requireDoc(!(flags & 0x8100), 'Encrypted or obfuscated DOC is not supported');
    requireDoc(version >= 0xc1, 'Pre-Word 97 DOC is not supported');
    // FibRgW, FibRgLw, then FibRgFcLcb. ccpText counts main-story UTF-16 units.
    const lw = 34 + doc.u16(32) * 2;
    const pairs = lw + 2 + doc.u16(lw) * 4;
    requireDoc(doc.u16(lw) >= 4 && doc.u16(pairs) > 33);
    const mainLength = doc.u32(lw + 14);
    requireDoc(mainLength <= MAX);
    const table = reader(stream(flags & 0x0200 ? '1Table' : '0Table'));
    const clx = reader(table.slice(doc.u32(pairs + 2 + 33 * 8), doc.u32(pairs + 6 + 33 * 8)));
    if (mainLength === 0) return '';
    let p = 0, tag;
    for (;;) {
      tag = clx.slice(p, 1)[0];
      if (tag !== 1) break;
      const n = clx.u16(p + 1);
      clx.slice(p + 3, n); p += 3 + n;
    }
    requireDoc(tag === 2, 'DOC has no supported text piece table');
    const n = clx.u32(p + 1);
    requireDoc(n >= 16 && (n - 4) % 12 === 0);
    const plc = reader(clx.slice(p + 5, n));
    const count = (n - 4) / 12;
    const chunks = [];
    let cp = plc.u32(0);
    requireDoc(cp === 0);
    for (let i = 0; i < count && cp < mainLength; i++) {
      const next = plc.u32((i + 1) * 4), units = Math.min(next, mainLength) - cp;
      const fc = plc.u32((count + 1) * 4 + i * 8 + 2);
      const compressed = Boolean(fc & 0x40000000), offset = fc & 0x3fffffff;
      requireDoc(next > cp && !(fc & 0x80000000) && (!compressed || offset % 2 === 0));
      const data = doc.slice(compressed ? offset / 2 : offset, units * (compressed ? 1 : 2));
      // Preserve UTF-16 units across piece boundaries, including split surrogates.
      if (compressed) chunks.push(decodeCompressed(data));
      else {
        const r = reader(data);
        for (let j = 0; j < units; j += 8192) {
          let chunk = '';
          for (let k = j; k < Math.min(j + 8192, units); k++) chunk += String.fromCharCode(r.u16(k * 2));
          chunks.push(chunk);
        }
      }
      cp = next;
    }
    requireDoc(cp >= mainLength);
    return chunks.join('');
  }

  function blocksFromText(text) {
    const blocks = [];
    let start = 0;
    for (let i = 0; i < text.length; i++) {
      if (text[i] === '\x07') {
        blocks.push({type: 'cell', text: text.slice(start, i)});
      } else if (text[i] === '\r') {
        if (text[i + 1] === '\x07') continue;
        blocks.push({type: 'paragraph', text: text.slice(start, i)});
      } else continue;
      start = i + 1;
    }
    if (start < text.length) blocks.push({type: 'paragraph', text: text.slice(start)});
    return blocks;
  }
  function parse(input) {
    const bytes = input instanceof ArrayBuffer ? new Uint8Array(input) : input;
    requireDoc(bytes instanceof Uint8Array, 'Expected ArrayBuffer or Uint8Array');
    requireDoc(bytes.length <= MAX, 'DOC exceeds the 32 MiB parser limit');
    const text = bodyText(compound(bytes));
    return {text, blocks: blocksFromText(text)};
  }
  // The approved legacy report uses fixed-width BEL-delimited table rows.
  // The final slot of each row is its separate, empty end-of-row marker.
  // Never slide a window or search adjoining rows to fill missing readings.
  function importData(bytes) {
    const cells = parse(bytes).text.split('\x07');
    const bad = 'Unsupported legacy weekly-report layout';
    const check = condition => requireDoc(condition, bad);
    const cell = i => (cells[i] ?? '').trim();
    const compact = i => cell(i).replace(/\s/g, '');
    function row(start, width) {
      check(start + width < cells.length && cells[start + width] === '');
      return cells.slice(start, start + width).map(s => s.trim());
    }
    const reading = value => {
      check(value === '' || (/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(value) &&
        value.length <= 40 && Number(value) <= Number.MAX_SAFE_INTEGER));
      return value;
    };
    check(compact(17) === '总累计' && compact(7).startsWith('距上次故障停机') &&
      [195,201].filter(i=>compact(i)==='空压机时间统计' && compact(i+13)==='总计').length===1);
    row(10, 10);
    const base = compact(195) === '空压机时间统计' ? 195 : 201;
    row(base+10, 5);
    row(base-1, 2);
    const compressorRows = [21, 32, 43].map(start => row(start, 10));
    const station = compressorRows[0][0].replace(/(?:\s*站)+$/u, '').trim();
    check(station && !/[\x00-\x1f]/.test(station) && compressorRows.slice(1).every(r => !r[0]));
    const compressors = compressorRows.map(r => ({unit: r[1], total: reading(r[7]), since_fault: reading(r[8])}));
    const compressor_ids = compressors.map(r => r.unit);
    check(compressor_ids.every(id => /^[\p{L}\p{N}_ -]{1,32}$/u.test(id)) && new Set(compressor_ids).size === 3);
    const generators = [16,22,28,34].map(n=>base+n).map((start, i) => {
      const r = row(start, 5), unit = r[0];
      check(i < 3 ? new RegExp(`^${i + 1}[#＃].*发电机$`).test(unit) : /柴油发电机$/.test(unit));
      return {unit, total: reading(r[3])};
    });
    const air = row(base+2, 2)[1].split(/[\r\n\x0b]+/).map(s => s.trim()).filter(Boolean);
    check(air.length === 2);
    const [air_a, air_b] = ['A', 'B'].map(unit => {
      const pattern = new RegExp(`^空压机\\s*${unit}\\s*机\\s*累计运行\\s*([\\d.]*)\\s*小时[。；;]?$`, 'i');
      const matches = air.map(s => pattern.exec(s)).filter(Boolean);
      check(matches.length === 1);
      return reading(matches[0][1]);
    });
    const lines = i => cell(i).split(/[\r\n\x0b]+/).map(s => s.trim());
    const fixedRow = (start, width) => cells[start + width] === ''
      ? cells.slice(start, start + width).map(s => s.trim().replace(/[\r\x0b]/g, '\n')) : [];
    const drainOffset = base - 195;
    const totals = 168 + drainOffset;
    const drainHeader = fixedRow(totals + 2, 5).slice(1).join('|') === '本周|本月|本年|历年' && /^全线排污量统计/.test(cell(totals));
    const leakHeader = [130,131,132,133,134,135].every((i, index) => compact(i) === (index % 2 ? '处理漏点' : '发现漏点'));
    const details = previousAnalysis({
      leakLines: lines(118), drainLines: lines(156),
      leakRowTotals: leakHeader && compact(137)==='1' ? fixedRow(137,10).slice(4) : leakHeader && compact(137)==='' ? fixedRow(137,10).slice(4) : [],
      leakTotals: leakHeader && compact(148) === '合计' ? fixedRow(148, 7).slice(1) : [],
      leakDetails: leakHeader ? [fixedRow(137, 10).slice(1, 4)] : [],
      drainDetails: compact(159) === '作业日期' && compact(160) === '作业位置及描述'
        ? Array.from({length: 1 + drainOffset / 6}, (_, i) => fixedRow(162 + i * 6, 5).slice(1)) : [],
      liquid: drainHeader ? fixedRow(totals + 8, 5).slice(1) : [],
      dust: drainHeader ? fixedRow(totals + 14, 5).slice(1) : [],
    });
    const covers = lines(0).map(s => /^(\d{4}|XXXX)\s*年\s*第\s*(\d{1,2}|XX)\s*期$/i.exec(s.normalize('NFKC'))).filter(Boolean);
    check(covers.length === 1);
    const period = globalThis.ReportDates.sourcePeriod(covers[0][1],covers[0][2],lines(0));
    return {station, compressor_ids, compressors, generators, air_a, air_b, ...details, period};
  }

  // Both formats use '' for a recognized blank, null for unavailable or
  // unparseable values, and a number (including zero) for explicit readings.
  function previousAnalysis({leakLines = [], drainLines = [], leakTotals = [], leakRowTotals = [],
    leakDetails = [], drainDetails = [], liquid = [], dust = []}) {
    const unique = (lines, pattern) => {
      const matches = lines.map(line => line.trim()).filter(line => pattern.test(line));
      return matches.length === 1 ? matches[0] : null;
    };
    const numeric = (raw, pattern = /^\d*$/) => {
      if (raw == null) return null;
      const text = raw.normalize('NFKC').trim();
      if (!text) return '';
      return pattern.test(text) && Number(text) <= Number.MAX_SAFE_INTEGER ? Number(text) : null;
    };
    const measures = (cells, prefix, unit) => Array.from({length: 4}, (_, i) => {
      const text = cells[i]?.normalize('NFKC').trim();
      return numeric(text?.replace(new RegExp(`^${prefix}\\s*`), '').replace(new RegExp(`\\s*${unit}$`, 'i'), ''), /^\d+(?:\.\d+)?$|^\.\d+$/);
    });
    const leakLine = unique(leakLines, /^本周\s*[，,]?\s*发现漏点/);
    const drainLine = unique(drainLines, /^本周.*进行排污作业/);
    const leak = {
      counts: [/(?:^本周\s*,?\s*发现漏点)\s*([^,。]*?)[处起](?=\s*[,。;.]|\s*$)/,
        /(?:^|,)\s*处理(?:完成|正常)\s*([^,。]*?)[处起](?=\s*[,。;.]|\s*$)/,
        /(?:^|,)\s*待处理\s*([^,。]*?)[处起](?=\s*[,。;.]|\s*$)/]
        .map(pattern => numeric(pattern.exec(leakLine?.normalize('NFKC') || '')?.[1])),
      rowTotals: Array.from({length: 6}, (_, i) => numeric(leakRowTotals[i])),
      totals: Array.from({length: 6}, (_, i) => numeric(leakTotals[i])),
      details: leakDetails.filter(row => row.some(Boolean)),
      detailRow: leakDetails[0]?.length === 3 ? leakDetails[0] : null,
    };
    const drain = {
      count: numeric(/进行排污作业\s*([^,。]*?)次\s*[。.]?$/.exec(drainLine?.normalize('NFKC') || '')?.[1]),
      details: drainDetails.filter(row => row.some(Boolean)),
      liquid: measures(liquid, '液体', 'm3'), dust: measures(dust, '粉尘', 'kg'),
    };
    const show = (v, unit = '') => v === '' ? '（空白）' : v == null ? '（未知）' : `${v}${unit}`;
    const detailLines = (rows, title, labels) => rows.map(row => `${title}：${labels.map((label, i) => `${label} ${show(row[i])}`).join('，')}`);
    const analysis = [
      `本周检漏：发现 ${show(leak.counts[0], '处')}，处理完成 ${show(leak.counts[1], '处')}，待处理 ${show(leak.counts[2], '处')}`,
      ...detailLines(leak.details, '检漏明细', ['发现日期', '漏点及状态', '处理措施及结果']),
      ...['周','月','年'].map((label, i) => `${label}累计：发现 ${show(leak.totals[i * 2])}，处理 ${show(leak.totals[i * 2 + 1])}`),
      `本周排污作业：${show(drain.count, '次')}`,
      ...detailLines(drain.details, '排污明细', ['管段', '场站', '作业日期', '作业位置及描述']),
      ...['本周','本月','本年','历年'].map((label, i) => `${label}排污量：液体 ${show(drain.liquid[i], ' m³')}，粉尘 ${show(drain.dust[i], ' kg')}`),
    ];
    return {analysis, previous_analysis: {leak, drain}};
  }
  globalThis.ReportLegacy = Object.freeze({parse, importData, previousAnalysis});
})();
