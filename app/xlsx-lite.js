/*
 * 轻量 xlsx 读写模块（无第三方依赖）
 * ---------------------------------------------------------------
 * 读取：解析 xlsx 的 ZIP + OOXML（sharedStrings / inlineStr / 数值）
 * 写出：生成最小可用的 xlsx（inlineStr + 冻结首行 + 列宽 + 表头加粗）
 * 同时支持浏览器与 Node。
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.XLSXLite = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  /* ------------------------- 基础工具 ------------------------- */

  function utf8Encode(str) { return new TextEncoder().encode(str); }
  function utf8Decode(bytes) { return new TextDecoder('utf-8').decode(bytes); }

  function decodeXml(s) {
    return String(s)
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, h) { return String.fromCodePoint(parseInt(h, 16)); })
      .replace(/&#(\d+);/g, function (_, d) { return String.fromCodePoint(parseInt(d, 10)); })
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
  }

  function escapeXml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function attr(tag, name) {
    var re = new RegExp('(?:^|\\s)' + name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*=\\s*"([^"]*)"');
    var m = String(tag).match(re);
    return m ? decodeXml(m[1]) : '';
  }

  function colIndex(ref) {
    var m = /^\$?([A-Za-z]+)/.exec(String(ref));
    if (!m) return 0;
    var s = m[1].toUpperCase();
    var n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
    return n - 1;
  }

  function colName(index) {
    var n = index + 1;
    var s = '';
    while (n > 0) {
      var r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  /* ------------------------- ZIP 读取 ------------------------- */

  function findEOCD(bytes) {
    var start = Math.max(0, bytes.length - 65557);
    for (var i = bytes.length - 22; i >= start; i--) {
      if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) return i;
    }
    return -1;
  }

  async function inflateRaw(data) {
    if (typeof DecompressionStream === 'function') {
      var ds = new DecompressionStream('deflate-raw');
      var stream = new Blob([data]).stream().pipeThrough(ds);
      return new Uint8Array(await new Response(stream).arrayBuffer());
    }
    if (typeof require === 'function') {
      try {
        var zlib = require('zlib');
        return new Uint8Array(zlib.inflateRawSync(data));
      } catch (err) { /* 继续抛出统一提示 */ }
    }
    throw new Error('当前浏览器不支持解压 xlsx，请使用 Chrome / Edge，或将文件另存为 CSV');
  }

  async function unzip(bytes) {
    var eocd = findEOCD(bytes);
    if (eocd < 0) throw new Error('不是有效的 xlsx / zip 文件');
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var count = dv.getUint16(eocd + 10, true);
    var cdOffset = dv.getUint32(eocd + 16, true);
    var off = cdOffset;
    var entries = [];
    for (var i = 0; i < count; i++) {
      if (dv.getUint32(off, true) !== 0x02014b50) break;
      var method = dv.getUint16(off + 10, true);
      var compSize = dv.getUint32(off + 20, true);
      var nameLen = dv.getUint16(off + 28, true);
      var extraLen = dv.getUint16(off + 30, true);
      var commentLen = dv.getUint16(off + 32, true);
      var localOff = dv.getUint32(off + 42, true);
      var name = utf8Decode(bytes.subarray(off + 46, off + 46 + nameLen));
      entries.push({ name: name, method: method, compSize: compSize, localOff: localOff });
      off += 46 + nameLen + extraLen + commentLen;
    }

    var files = {};
    for (var k = 0; k < entries.length; k++) {
      var e = entries[k];
      if (dv.getUint32(e.localOff, true) !== 0x04034b50) continue;
      var lNameLen = dv.getUint16(e.localOff + 26, true);
      var lExtraLen = dv.getUint16(e.localOff + 28, true);
      var start = e.localOff + 30 + lNameLen + lExtraLen;
      var raw = bytes.subarray(start, start + e.compSize);
      if (e.method === 8) files[e.name] = await inflateRaw(raw);
      else files[e.name] = raw;
    }
    return files;
  }

  /* ------------------------- xlsx 解析 ------------------------- */

  function parseSharedStrings(xml) {
    var out = [];
    if (!xml) return out;
    var re = /<si\b[^>]*(?:\/>|>([\s\S]*?)<\/si>)/g;
    var m;
    while ((m = re.exec(xml))) {
      var body = m[1] || '';
      var text = '';
      var tre = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
      var tm;
      while ((tm = tre.exec(body))) text += decodeXml(tm[1]);
      out.push(text);
    }
    return out;
  }

  function valueTag(body) {
    var m = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(body);
    return m ? decodeXml(m[1]) : '';
  }

  function inlineText(body) {
    var text = '';
    var tre = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    var m;
    while ((m = tre.exec(body))) text += decodeXml(m[1]);
    return text;
  }

  /** 解析 styles.xml，返回 cellXfs 下标 → 是否百分比格式 */
  function parsePercentStyles(xml) {
    var pct = [];
    if (!xml) return pct;
    var custom = {};
    var nre = /<numFmt\b([^>]*?)\/?>/g;
    var nm;
    while ((nm = nre.exec(xml))) {
      var id = attr(nm[1], 'numFmtId');
      if (id != null) custom[id] = decodeXml(attr(nm[1], 'formatCode') || '');
    }
    var block = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (!block) return pct;
    var xre = /<xf\b([^>]*?)\/?>/g;
    var xm;
    while ((xm = xre.exec(block[1]))) {
      var fmtId = attr(xm[1], 'numFmtId');
      var code = custom[fmtId];
      pct.push(fmtId === '9' || fmtId === '10' || (code != null && /%/.test(code)));
    }
    return pct;
  }

  function parseSheet(xml, shared, pctStyles) {
    var rows = [];
    var pctRows = [];
    var rowRe = /<row\b([^>]*)(?:\/>|>([\s\S]*?)<\/row>)/g;
    var rm;
    while ((rm = rowRe.exec(xml))) {
      var body = rm[2] || '';
      var cells = [];
      var pctRow = [];
      var lastCol = -1;
      var cellRe = /<c\b([^>]*)(?:\/>|>([\s\S]*?)<\/c>)/g;
      var cm;
      while ((cm = cellRe.exec(body))) {
        var cAttrs = cm[1] || '';
        var inner = cm[2] || '';
        var ref = attr(cAttrs, 'r');
        var col = ref ? colIndex(ref) : lastCol + 1;
        lastCol = col;
        var type = attr(cAttrs, 't');
        var styleId = parseInt(attr(cAttrs, 's') || '0', 10);
        if (pctStyles && pctStyles[styleId]) pctRow[col] = true;
        var value = '';
        if (type === 's') {
          var idx = parseInt(valueTag(inner), 10);
          value = shared[idx] == null ? '' : shared[idx];
        } else if (type === 'inlineStr') {
          value = inlineText(inner);
        } else {
          var v = valueTag(inner);
          if (type === 'str' || type === 'd' || type === 'b') value = v;
          else if (v !== '' && isFinite(Number(v))) value = Number(v);
          else value = v;
        }
        cells[col] = value;
      }
      var arr = [];
      for (var i = 0; i < cells.length; i++) arr.push(cells[i] === undefined ? '' : cells[i]);
      if (arr.length) {
        rows.push(arr);
        for (var j = 0; j < arr.length; j++) if (pctRow[j] === undefined) pctRow[j] = false;
        pctRows.push(pctRow);
      }
    }
    return { rows: rows, pct: pctRows };
  }

  function normalizeTarget(target) {
    var t = String(target || '').replace(/\\/g, '/');
    if (!t) return '';
    if (t.charAt(0) === '/') return t.slice(1);
    if (t.indexOf('xl/') === 0) return t;
    return 'xl/' + t.replace(/^\.\//, '');
  }

  /**
   * 读取 xlsx
   * @param {ArrayBuffer|Uint8Array} input
   * @returns {Promise<{sheets:Array<{name:string, rows:Array}>}>}
   */
  async function readWorkbook(input) {
    var bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
    var files = await unzip(bytes);
    var wbXml = files['xl/workbook.xml'] ? utf8Decode(files['xl/workbook.xml']) : '';
    if (!wbXml) throw new Error('缺少 xl/workbook.xml，可能不是标准的 .xlsx 文件');

    var relsXml = files['xl/_rels/workbook.xml.rels'] ? utf8Decode(files['xl/_rels/workbook.xml.rels']) : '';
    var rels = {};
    var rre = /<Relationship\b([^>]*?)\/?>/g;
    var rmm;
    while ((rmm = rre.exec(relsXml))) {
      var tag = rmm[1];
      rels[attr(tag, 'Id')] = normalizeTarget(attr(tag, 'Target'));
    }

    var defs = [];
    var sre = /<sheet\b([^>]*?)\/?>/g;
    var sm;
    while ((sm = sre.exec(wbXml))) {
      var st = sm[1];
      defs.push({ name: attr(st, 'name') || ('Sheet' + (defs.length + 1)), rid: attr(st, 'r:id') });
    }

    var shared = parseSharedStrings(files['xl/sharedStrings.xml'] ? utf8Decode(files['xl/sharedStrings.xml']) : '');
    var pctStyles = parsePercentStyles(files['xl/styles.xml'] ? utf8Decode(files['xl/styles.xml']) : '');
    var sheets = [];
    for (var i = 0; i < defs.length; i++) {
      var path = rels[defs[i].rid] || ('xl/worksheets/sheet' + (i + 1) + '.xml');
      if (!files[path]) continue;
      var parsedSheet = parseSheet(utf8Decode(files[path]), shared, pctStyles);
      sheets.push({ name: defs[i].name, rows: parsedSheet.rows, pct: parsedSheet.pct });
    }

    if (!sheets.length) {
      var fallback = files['xl/worksheets/sheet1.xml'];
      if (!fallback) throw new Error('未找到工作表数据');
      var parsedFallback = parseSheet(utf8Decode(fallback), shared, pctStyles);
      sheets.push({ name: 'Sheet1', rows: parsedFallback.rows, pct: parsedFallback.pct });
    }
    return { sheets: sheets };
  }

  /* ------------------------- ZIP 写出 ------------------------- */

  var CRC_TABLE = (function () {
    var table = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  function utf8Bytes(str) { return new TextEncoder().encode(str); }

  function zipStore(files) {
    var locals = [];
    var centrals = [];
    var offset = 0;

    files.forEach(function (f) {
      var name = utf8Bytes(f.name);
      var data = f.data instanceof Uint8Array ? f.data : utf8Bytes(f.data);
      var crc = crc32(data);
      var size = data.length;

      var local = new Uint8Array(30 + name.length);
      var ldv = new DataView(local.buffer);
      ldv.setUint32(0, 0x04034b50, true);
      ldv.setUint16(4, 20, true);
      ldv.setUint16(6, 0x0800, true);
      ldv.setUint16(8, 0, true);
      ldv.setUint16(10, 0, true);
      ldv.setUint16(12, 0x21, true);
      ldv.setUint32(14, crc, true);
      ldv.setUint32(18, size, true);
      ldv.setUint32(22, size, true);
      ldv.setUint16(26, name.length, true);
      ldv.setUint16(28, 0, true);
      local.set(name, 30);

      var central = new Uint8Array(46 + name.length);
      var cdv = new DataView(central.buffer);
      cdv.setUint32(0, 0x02014b50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true);
      cdv.setUint16(10, 0, true);
      cdv.setUint16(12, 0, true);
      cdv.setUint16(14, 0x21, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, size, true);
      cdv.setUint32(24, size, true);
      cdv.setUint16(28, name.length, true);
      cdv.setUint16(30, 0, true);
      cdv.setUint16(32, 0, true);
      cdv.setUint16(34, 0, true);
      cdv.setUint16(36, 0, true);
      cdv.setUint32(38, 0, true);
      cdv.setUint32(42, offset, true);
      central.set(name, 46);

      locals.push(local, data);
      centrals.push(central);
      offset += local.length + size;
    });

    var centralSize = centrals.reduce(function (n, c) { return n + c.length; }, 0);
    var eocd = new Uint8Array(22);
    var edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true);
    edv.setUint16(8, files.length, true);
    edv.setUint16(10, files.length, true);
    edv.setUint32(12, centralSize, true);
    edv.setUint32(16, offset, true);

    var total = offset + centralSize + 22;
    var out = new Uint8Array(total);
    var pos = 0;
    locals.forEach(function (chunk) { out.set(chunk, pos); pos += chunk.length; });
    centrals.forEach(function (chunk) { out.set(chunk, pos); pos += chunk.length; });
    out.set(eocd, pos);
    return out;
  }

  /* ------------------------- xlsx 写出 ------------------------- */

  function safeSheetName(name, used) {
    var base = String(name == null ? '' : name).replace(/[\\\/?*\[\]:]/g, '_').replace(/^'+|'+$/g, '').slice(0, 31) || 'Sheet';
    var candidate = base;
    var i = 2;
    while (used[candidate]) {
      var suffix = '(' + i + ')';
      candidate = base.slice(0, 31 - suffix.length) + suffix;
      i++;
    }
    used[candidate] = true;
    return candidate;
  }

  function displayWidth(value) {
    var s = String(value == null ? '' : value);
    var w = 0;
    for (var i = 0; i < s.length; i++) w += s.charCodeAt(i) > 255 ? 2 : 1;
    return w;
  }

  /* 单元格填充色：写 { v: 值, fill: 'yellow' } 即可带底色 */
  var FILL_PALETTE = {
    yellow: 'FFFFF2CC',
    green: 'FFE2EFDA',
    blue: 'FFDDEBF7',
    orange: 'FFFCE4D6',
    gray: 'FFF2F2F2',
    red: 'FFFFC7CE',
    band: 'FFF7F9FC',
    header2: 'FF4472C4'
  };
  var FILL_ORDER = ['yellow', 'green', 'blue', 'orange', 'gray', 'red', 'band', 'header2'];

  function fillIndex(key) {
    if (!key) return -1;
    var i = FILL_ORDER.indexOf(String(key).toLowerCase());
    return i;
  }

  /** 0=普通 1=表头加粗；带底色时 2+颜色序号*2（+1 加粗）；+14 表示水平居中 */
  function styleIndex(fillKey, bold, center) {
    var fi = fillIndex(fillKey);
    var base = fi < 0 ? (bold ? 1 : 0) : (2 + fi * 2 + (bold ? 1 : 0));
    return center ? base + 14 : base;
  }

  function cellValue(v) {
    if (v && typeof v === 'object' && !Array.isArray(v) && 'v' in v) return v.v;
    return v;
  }

  /** 0=普通，1=表头（深蓝底白字）；带底色时 2+颜色序号*2（+1 加粗）；+18 表示水平居中 */
  var CENTER_OFFSET = 2 + FILL_ORDER.length * 2;
  var LEFT_STYLE = CENTER_OFFSET * 2;
  var LEFT_WRAP_INDEX = LEFT_STYLE + 1;
  var LINK_STYLE = LEFT_WRAP_INDEX + 1;

  function styleIndex(fillKey, bold, center) {
    var fi = fillIndex(fillKey);
    var base = fi < 0 ? (bold ? 1 : 0) : (2 + fi * 2 + (bold ? 1 : 0));
    return center ? base + CENTER_OFFSET : base;
  }

  function cellValue(v) {
    if (v && typeof v === 'object' && !Array.isArray(v) && 'v' in v) return v.v;
    return v;
  }

  function cellFill(v) {
    if (v && typeof v === 'object' && !Array.isArray(v) && 'v' in v) return v.fill || null;
    return null;
  }

  function cellXml(value, ref, isHead, center, band, forceLeft, wrap, link) {
    var fillKey = cellFill(value);
    var v = cellValue(value);
    var si;
    if (link) si = LINK_STYLE;
    else if (forceLeft) si = wrap ? LEFT_WRAP_INDEX : LEFT_STYLE;
    else if (isHead) si = 1;
    else if (fillKey) si = styleIndex(fillKey, false, center);
    else if (band) si = styleIndex('band', false, center);
    else si = styleIndex(null, false, center);
    var s = ' s="' + si + '"';
    if (v == null || v === '') return '<c r="' + ref + '"' + s + '/>';
    if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '"' + s + '><v>' + v + '</v></c>';
    if (typeof v === 'boolean') return '<c r="' + ref + '"' + s + ' t="b"><v>' + (v ? 1 : 0) + '</v></c>';
    return '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + escapeXml(v) + '</t></is></c>';
  }

  /**
   * 生成一个工作表
   * sheet: { name, rows, headerRow, freeze, landscape, fitToPage, centerCols,
   *          mergeCols, autoMerge, bandRows, excelTable }
   */
  function sheetXml(sheet, tableRId) {
    var rows = sheet.rows || [];
    var headerRow = (typeof sheet.headerRow === 'number' && sheet.headerRow >= 0) ? sheet.headerRow : 0;
    var freeze = (typeof sheet.freeze === 'number') ? sheet.freeze : headerRow + 1;
    var landscape = sheet.landscape !== false;
    var fitToPage = sheet.fitToPage !== false;
    var centerCols = sheet.centerCols || [];
    var merged = !!(tableRId && sheet.excelTable);

    var maxCols = 0;
    rows.forEach(function (row) { maxCols = Math.max(maxCols, row.length); });

    // 按内容自适应列宽，并按列名做上限约束，让表格宽窄匀称
    function autoWidth(ci) {
      var headText = String(cellValue((rows[headerRow] || [])[ci]) == null ? '' : cellValue((rows[headerRow] || [])[ci]));
      var min = 8, max = 24;
      if (/序号|排名|名次|人数|家数|标包数/.test(headText)) { min = 6; max = 10; }
      else if (/备注|说明/.test(headText)) { min = 12; max = 20; }
      else if (/名称|投标人|厂家|单位|第一名/.test(headText)) { min = 12; max = 30; }
      else if (/价格|金额|报价|基准价|折扣率|得分|偏差率|权重|系数|区间/.test(headText)) { min = 11; max = 22; }

      var contentMax = 0;
      for (var r = headerRow; r < rows.length; r++) {
        var v = cellValue((rows[r] || [])[ci]);
        if (v == null || v === '') continue;
        var w = displayWidth(v) + (typeof v === 'number' ? 1 : 0);
        if (w > contentMax) contentMax = w;
      }
      // 第一列还要容纳信息块的标签（项目名称、最高限值、基准价(万元) 等）
      if (ci === 0) {
        var labelMax = 0;
        for (var r2 = 0; r2 < headerRow && r2 < rows.length; r2++) {
          var lv = cellValue((rows[r2] || [])[0]);
          if (lv == null || lv === '') continue;
          var lw = displayWidth(lv);
          if (lw > labelMax) labelMax = lw;
        }
        if (labelMax > 0) {
          min = Math.max(min, 12);
          max = Math.max(max, 18);
          if (labelMax > contentMax) contentMax = labelMax;
        }
      }
      var headerW = displayWidth(headText) + 2;
      var w2 = Math.max(contentMax + 2, Math.min(headerW, max));
      w2 = Math.max(min, Math.min(max, w2));
      return w2;
    }

    var colXml = '';
    var fixedWidths = sheet.colWidths || {};
    for (var c = 0; c < maxCols; c++) {
      var cw = (fixedWidths[c] != null) ? fixedWidths[c] : autoWidth(c);
      colXml += '<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + cw + '" customWidth="1"/>';
    }

    /* ---------- 合并单元格（先算，便于左对齐） ---------- */
    var merges = [];
    var leftAnchors = Object.create(null);
    if (sheet.autoMerge !== false) {
      for (var r0 = 0; r0 < headerRow && r0 < rows.length; r0++) {
        var rr = rows[r0] || [];
        if (rr.length === 2 && maxCols > 2) {
          merges.push('B' + (r0 + 1) + ':' + colName(maxCols - 1) + (r0 + 1));
          leftAnchors['B' + (r0 + 1)] = true;
        }
      }
    }
    (sheet.mergeCols || []).forEach(function (ci) {
      var start = -1;
      var prev = null;
      for (var r = headerRow + 1; r < rows.length; r++) {
        var v = cellValue((rows[r] || [])[ci]);
        var key = (v == null || v === '') ? '' : String(v);
        if (start < 0) { start = r; prev = key; continue; }
        if (key !== prev) {
          if (prev !== '' && r - start > 1) merges.push(colName(ci) + (start + 1) + ':' + colName(ci) + r);
          start = r; prev = key;
        }
      }
      if (start >= 0 && prev !== '' && rows.length - start > 1) {
        merges.push(colName(ci) + (start + 1) + ':' + colName(ci) + rows.length);
      }
    });

    var links = sheet.hyperlinks || [];
    var linkRefs = Object.create(null);
    links.forEach(function (l) { if (l && l.ref) linkRefs[l.ref] = true; });

    var wrapRows = sheet.wrapRows || [];
    var rowHeights = sheet.rowHeights || {};
    var band = sheet.bandRows !== false && !merged;
    var dataHeight = sheet.rowHeight > 0 ? sheet.rowHeight : 0;
    var rowXml = '';
    rows.forEach(function (row, r) {
      var isHead = (r === headerRow);
      var useBand = band && r > headerRow && ((r - headerRow) % 2 === 0);
      var htVal = isHead ? 26 : (rowHeights[r] != null ? rowHeights[r] : dataHeight);
      var ht = htVal ? ' ht="' + htVal + '" customHeight="1"' : '';
      rowXml += '<row r="' + (r + 1) + '"' + ht + '>';
      row.forEach(function (v, ci) {
        var ref = colName(ci) + (r + 1);
        var center = r >= headerRow && centerCols.indexOf(ci) >= 0;
        rowXml += cellXml(v, ref, isHead, center, useBand, !!leftAnchors[ref], wrapRows.indexOf(r) >= 0, !!linkRefs[ref]);
      });
      rowXml += '</row>';
    });

    var mergeXml = merges.length
      ? '<mergeCells count="' + merges.length + '">'
        + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('')
        + '</mergeCells>'
      : '';

    var linkXml = '';
    if (links.length) {
      linkXml = '<hyperlinks>' + links.map(function (l) {
        if (!l || !l.ref) return '';
        var attrs = ' ref="' + l.ref + '"';
        if (l.location) attrs += ' location="' + String(l.location).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;') + '"';
        if (l.display) attrs += ' display="' + String(l.display).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;') + '"';
        return '<hyperlink' + attrs + '/>';
      }).join('') + '</hyperlinks>';
    }

    var paneXml = freeze > 0
      ? '<pane ySplit="' + freeze + '" topLeftCell="A' + (freeze + 1) + '" activePane="bottomLeft" state="frozen"/>'
      : '';

    var tableParts = tableRId
      ? '<tableParts count="1"><tablePart r:id="' + tableRId + '"/></tableParts>'
      : '';

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
      + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + (fitToPage ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '')
      + '<sheetViews><sheetView workbookViewId="0">' + paneXml + '</sheetView></sheetViews>'
      + '<sheetFormatPr defaultRowHeight="16"/>'
      + (colXml ? '<cols>' + colXml + '</cols>' : '')
      + '<sheetData>' + rowXml + '</sheetData>'
      + mergeXml
      + linkXml
      + '<printOptions horizontalCentered="1"/>'
      + '<pageMargins left="0.3" right="0.3" top="0.45" bottom="0.45" header="0.3" footer="0.3"/>'
      + '<pageSetup paperSize="9" orientation="' + (landscape ? 'landscape' : 'portrait') + '"'
      + ' fitToWidth="1" fitToHeight="0" horizontalDpi="300" verticalDpi="300"/>'
      + tableParts
      + '</worksheet>';
  }

  function tableDef(sheet, index) {
    if (!sheet.excelTable) return null;
    var rows = sheet.rows || [];
    var hr = (typeof sheet.headerRow === 'number' && sheet.headerRow >= 0) ? sheet.headerRow : 0;
    if (!rows.length || hr >= rows.length) return null;
    var head = rows[hr] || [];
    var names = [];
    for (var c = 0; c < head.length; c++) {
      var v = cellValue(head[c]);
      if (v == null || v === '') break;
      names.push(String(v));
    }
    if (names.length < 2 || rows.length <= hr + 1) return null;
    // 列名去重（Excel 要求唯一）
    var seen = Object.create(null);
    names = names.map(function (n, i) {
      var base = n;
      var k = 2;
      while (seen[n]) { n = base + k; k += 1; }
      seen[n] = true;
      return n;
    });
    var ref = 'A' + (hr + 1) + ':' + colName(names.length - 1) + rows.length;
    return {
      id: index + 1,
      name: 'Table' + (index + 1),
      ref: ref,
      cols: names
    };
  }

  /**
   * 生成 xlsx
   * @param {Array<{name:string, rows:Array<Array>, headerRow?:number}>} sheets
   * @returns {Uint8Array}
   */
  function writeWorkbook(sheets) {
    if (!sheets || !sheets.length) sheets = [{ name: 'Sheet1', rows: [] }];
    var used = Object.create(null);
    var names = sheets.map(function (s) { return safeSheetName(s.name, used); });
    var files = [];

    var tables = sheets.map(function (s, i) { return tableDef(s, i); });
    var tableList = [];

    var types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
      + sheets.map(function (s, i) {
        return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
      }).join('')
      + tables.filter(Boolean).map(function (t) {
        return '<Override PartName="/xl/tables/table' + t.id + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>';
      }).join('')
      + '</Types>';

    files.push({ name: '[Content_Types].xml', data: utf8Bytes(types) });
    files.push({
      name: '_rels/.rels',
      data: utf8Bytes('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        + '</Relationships>')
    });

    var sheetTags = sheets.map(function (s, i) {
      return '<sheet name="' + escapeXml(names[i]) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
    }).join('');

    // 打印时每页重复表头
    var namesXml = '';
    var titleDefs = [];
    sheets.forEach(function (s, i) {
      if (s.printTitles === false) return;
      var hr = (typeof s.headerRow === 'number' && s.headerRow >= 0) ? s.headerRow : 0;
      var ref = "'" + names[i].replace(/'/g, "''") + "'!$" + (hr + 1) + ":$" + (hr + 1);
      titleDefs.push('<definedName name="_xlnm.Print_Titles" localSheetId="' + i + '">' + escapeXml(ref) + '</definedName>');
    });
    if (titleDefs.length) namesXml = '<definedNames>' + titleDefs.join('') + '</definedNames>';

    var workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
      + '<sheets>' + sheetTags + '</sheets>' + namesXml + '</workbook>';
    files.push({ name: 'xl/workbook.xml', data: utf8Bytes(workbook) });

    var relTags = sheets.map(function (s, i) {
      return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
    }).join('');
    relTags += '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    files.push({
      name: 'xl/_rels/workbook.xml.rels',
      data: utf8Bytes('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + relTags + '</Relationships>')
    });

    // 样式：细边框 + 深蓝表头白字 + 隔行浅底 + 关注厂家黄底 + 可选居中
    var fillTags = '<fill><patternFill patternType="none"/></fill>'
      + '<fill><patternFill patternType="gray125"/></fill>'
      + '<fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/><bgColor indexed="64"/></patternFill></fill>';
    FILL_ORDER.forEach(function (key) {
      fillTags += '<fill><patternFill patternType="solid"><fgColor rgb="' + FILL_PALETTE[key] + '"/><bgColor indexed="64"/></patternFill></fill>';
    });
    var headerFillId = 3 + FILL_ORDER.indexOf('header2');

    var borderXml = '<border>'
      + '<left style="thin"><color rgb="FFBFBFBF"/></left>'
      + '<right style="thin"><color rgb="FFBFBFBF"/></right>'
      + '<top style="thin"><color rgb="FFBFBFBF"/></top>'
      + '<bottom style="thin"><color rgb="FFBFBFBF"/></bottom>'
      + '<diagonal/></border>';

    function leftXf(fontId, wrap) {
      return '<xf numFmtId="0" fontId="' + fontId + '" fillId="0" borderId="1" xfId="0"'
        + ' applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"'
        + (wrap ? ' wrapText="1"' : '') + '/></xf>';
    }

    function xfXml(fontId, fillId, center, wrap) {
      var align = center
        ? ' horizontal="center" vertical="center"' + (wrap ? ' wrapText="1"' : '')
        : ' vertical="center"';
      return '<xf numFmtId="0" fontId="' + fontId + '" fillId="' + fillId + '" borderId="1" xfId="0"'
        + ' applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        + '<alignment' + align + '/></xf>';
    }

    var xfTags = '';
    xfTags += xfXml(0, 0, false, false);                                  // 0 普通
    xfTags += xfXml(2, headerFillId, true, true);                         // 1 表头（白字深蓝底）
    for (var pi = 0; pi < FILL_ORDER.length; pi++) {
      var pid = 3 + pi;
      xfTags += xfXml(0, pid, false, false);                              // 底色
      xfTags += xfXml(1, pid, false, false);                              // 底色+加粗
    }
    xfTags += xfXml(0, 0, true, false);                                   // 居中
    xfTags += xfXml(2, headerFillId, true, true);                         // 表头（居中版）
    for (var pj = 0; pj < FILL_ORDER.length; pj++) {
      var pid2 = 3 + pj;
      xfTags += xfXml(0, pid2, true, false);
      xfTags += xfXml(1, pid2, true, false);
    }

    xfTags += leftXf(0, false);
    xfTags += leftXf(0, true);
    var totalXfs = 2 + FILL_ORDER.length * 2 + 2 + FILL_ORDER.length * 2 + 2;
    xfTags += '<xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0"'
      + ' applyFont="1" applyBorder="1" applyAlignment="1">'
      + '<alignment horizontal="left" vertical="center"/></xf>';
    totalXfs += 1;
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
      + '<fonts count="4"><font><sz val="10.5"/><name val="微软雅黑"/></font>'
      + '<font><b/><sz val="10.5"/><name val="微软雅黑"/></font>'
      + '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="微软雅黑"/></font>'
      + '<font><sz val="10.5"/><color rgb="FF0563C1"/><u/><name val="微软雅黑"/></font></fonts>'
      + '<fills count="' + (3 + FILL_ORDER.length) + '">' + fillTags + '</fills>'
      + '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' + borderXml + '</borders>'
      + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      + '<cellXfs count="' + totalXfs + '">' + xfTags + '</cellXfs>'
      + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
      + '</styleSheet>';
    files.push({ name: 'xl/styles.xml', data: utf8Bytes(styles) });

    sheets.forEach(function (sh, i) {
      var t = tables[i];
      var rId = t ? 'rId1' : null;
      files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: utf8Bytes(sheetXml(sh, rId)) });
      if (t) {
        tableList.push(t);
        files.push({
          name: 'xl/worksheets/_rels/sheet' + (i + 1) + '.xml.rels',
          data: utf8Bytes('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table' + t.id + '.xml"/>'
            + '</Relationships>')
        });
        files.push({
          name: 'xl/tables/table' + t.id + '.xml',
          data: utf8Bytes('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            + '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
            + ' id="' + t.id + '" name="' + t.name + '" displayName="' + t.name + '" ref="' + t.ref + '" totalsRowShown="0">'
            
            + '<tableColumns count="' + t.cols.length + '">'
            + t.cols.map(function (n, ci) { return '<tableColumn id="' + (ci + 1) + '" name="' + escapeXml(n) + '"/>'; }).join('')
            + '</tableColumns>'
            + '<tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0"'
            + ' showRowStripes="1" showColumnStripes="0"/>'
            + '</table>')
        });
      }
    });

    return zipStore(files);
  }

  /* ------------------------- 网页 / MHTML 表格 ------------------------- */

  /** 按 UTF-8 解码，失败时退回 GBK */
  function decodeBytesText(bytes) {
    var arr = (bytes instanceof Uint8Array) ? bytes : new Uint8Array(bytes || []);
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(arr);
    } catch (e) { }
    try { return new TextDecoder('gbk').decode(arr); } catch (e) { }
    try { return new TextDecoder('utf-8').decode(arr); } catch (e) { return ''; }
  }

  /** 解码 quoted-printable 文本 */
  function decodeQuotedPrintable(str) {
    var s = String(str).replace(/=\r?\n/g, '');
    var out = [];
    for (var i = 0; i < s.length; i++) {
      var ch = s.charAt(i);
      if (ch === '=' && /^[0-9A-Fa-f]{2}$/.test(s.substr(i + 1, 2))) {
        out.push(parseInt(s.substr(i + 1, 2), 16));
        i += 2;
      } else {
        out.push(s.charCodeAt(i) & 0xFF);
      }
    }
    return decodeBytesText(new Uint8Array(out));
  }

  /** 从 MHTML 里取出所有 text/html 段（部分平台会把一页拆成多个 HTML 段） */
  function readMhtmlHtml(bytes) {
    var raw = decodeBytesText(bytes);
    var bm = raw.match(/boundary\s*=\s*"?([^"\s;]+)"?/i);
    var parts = bm ? raw.split('--' + bm[1]) : [raw];
    var html = '';
    for (var i = 0; i < parts.length; i++) {
      var part = parts[i];
      if (!/Content-Type:\s*text\/html/i.test(part)) continue;
      var split = part.search(/\r?\n\r?\n/);
      if (split < 0) continue;
      var body = part.slice(split).replace(/^\r?\n\r?\n/, '');
      if (/Content-Transfer-Encoding:\s*base64/i.test(part)) {
        var b64 = body.replace(/\s+/g, '');
        try {
          var bin = atob(b64);
          var arr = new Uint8Array(bin.length);
          for (var k = 0; k < bin.length; k++) arr[k] = bin.charCodeAt(k) & 0xFF;
          html += decodeBytesText(arr);
        } catch (e) { html += body; }
      } else if (/Content-Transfer-Encoding:\s*quoted-printable/i.test(part)) {
        html += decodeQuotedPrintable(body);
      } else {
        html += body;
      }
    }
    return html || raw;
  }

  /**
   * 国网开标记录页使用 DevExpress 网格：tr.dx-data-row + td[aria-label="列 X, 值 Y"]。
   * 直接从 aria-label 取值比依赖页面显示文本/列可见性更稳（列被隐藏或文字被截断也不影响）。
   * 返回与 Excel 模板一致的二维表；不是该结构时返回 null，交回通用表格解析。
   */
  function dxGridRows(doc) {
    var trs = doc.querySelectorAll('tr.dx-row.dx-data-row');
    if (!trs.length) return null;
    var FIELD_MAP = {
      '序号': 'seq', '分标名称': 'sectionName', '分标编号': 'sectionNo', '分包名称': 'packageName',
      '轮次': 'round', '项目单位': 'unit', '投标人名称': 'company', '折扣率': 'discount',
      '投标价格': 'price', '开标备注': 'remark'
    };
    var out = [['序号', '分标名称', '分标编号', '分包名称', '轮次', '项目单位', '投标人名称', '折扣率', '投标价格', '开标备注']];
    Array.prototype.forEach.call(trs, function (tr) {
      var rec = { seq: '', sectionName: '', sectionNo: '', packageName: '', round: '', unit: '', company: '', discount: '', price: '', remark: '' };
      Array.prototype.forEach.call(tr.querySelectorAll('td[role="gridcell"]'), function (td) {
        var m = String(td.getAttribute('aria-label') || '').match(/^列\s*([^,]+),\s*值\s*([\s\S]*)$/);
        if (!m) return;
        var field = FIELD_MAP[m[1].trim()];
        if (field) rec[field] = m[2].trim();
      });
      if (!rec.company) return;
      out.push([String(out.length), rec.sectionName, rec.sectionNo, rec.packageName, rec.round, rec.unit, rec.company, rec.discount, rec.price, rec.remark || '无']);
    });
    return out.length > 1 ? out : null;
  }

  /** 把网页里最大的那张表格转成二维数组（表头在另一张小表里时会自动拼上） */
  function htmlToRows(html) {
    if (typeof DOMParser === 'undefined') return [];
    var doc;
    try { doc = new DOMParser().parseFromString(String(html || ''), 'text/html'); } catch (e) { return []; }
    var gridRows = dxGridRows(doc);
    if (gridRows) return gridRows;
    var tables = Array.prototype.slice.call(doc.querySelectorAll('table')).map(function (t) {
      return Array.prototype.map.call(t.rows || [], function (tr) {
        return Array.prototype.map.call(tr.cells, function (cell) {
          return (cell.textContent || '').replace(/\s+/g, ' ').trim();
        });
      });
    }).filter(function (rows) { return rows.length > 0; });
    if (!tables.length) return [];

    var bestIdx = 0, bestScore = 0;
    tables.forEach(function (rows, i) {
      var score = rows.length * Math.max(1, rows[0].length);
      if (score > bestScore) { bestScore = score; bestIdx = i; }
    });

    var out = tables[bestIdx];
    // 很多平台把表头单独放在一张小表里，这里把紧邻的小表拼到前面
    if (bestIdx > 0) {
      var prev = tables[bestIdx - 1];
      var cols = out[0] ? out[0].length : 0;
      if (prev.length <= 3 && prev[0] && prev[0].length === cols && prev[0].length > 1) {
        out = prev.concat(out);
      }
    }
    return out;
  }

  /** 读取 .html / .htm / .mhtml / .mht，返回表格二维数组 */
  function readTableFile(bytes, fileName) {
    var lower = String(fileName || '').toLowerCase();
    var html = /\.(mhtml|mht)$/.test(lower) ? readMhtmlHtml(bytes) : decodeBytesText(bytes);
    return htmlToRows(html);
  }

  /* ------------------------- 旧版 .xls（按需加载 SheetJS） ------------------------- */

  var sheetJsPromise = null;
  function loadSheetJS() {
    var g = typeof globalThis !== 'undefined' ? globalThis : (typeof window !== 'undefined' ? window : this);
    if (g.XLSX) return Promise.resolve(g.XLSX);
    if (sheetJsPromise) return sheetJsPromise;
    if (typeof document !== 'undefined') {
      sheetJsPromise = new Promise(function (resolve, reject) {
        var s = document.createElement('script');
        s.src = 'vendor/xlsx.full.min.js';
        s.onload = function () {
          if (g.XLSX) resolve(g.XLSX);
          else reject(new Error('SheetJS 加载成功但未取得 XLSX 对象'));
        };
        s.onerror = function () { reject(new Error('缺少 vendor/xlsx.full.min.js，无法读取 .xls')); };
        document.head.appendChild(s);
      });
      return sheetJsPromise;
    }
    if (typeof require === 'function') {
      try {
        g.XLSX = require('./vendor/xlsx.full.min.js');
        sheetJsPromise = Promise.resolve(g.XLSX);
      } catch (e) {
        sheetJsPromise = Promise.reject(new Error('缺少 vendor/xlsx.full.min.js，无法读取 .xls'));
      }
      return sheetJsPromise;
    }
    sheetJsPromise = Promise.reject(new Error('当前环境不支持 .xls'));
    return sheetJsPromise;
  }

  /** 读取 .xls（BIFF），返回与 readWorkbook 一致的 { sheets: [{ name, rows }] } */
  async function readXlsWorkbook(input) {
    var XLSX = await loadSheetJS();
    var wb = XLSX.read(input, { type: 'array' });
    var sheets = [];
    (wb.SheetNames || []).forEach(function (name) {
      var ws = wb.Sheets[name];
      if (!ws) return;
      var rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
      sheets.push({ name: name, rows: rows });
    });
    return { sheets: sheets };
  }

  /* ------------------------- CSV / 分隔文本 ------------------------- */

  function parseDelimited(text, delimiter) {
    var s = String(text || '').replace(/^\uFEFF/, '');
    if (!delimiter) {
      var firstLine = s.split(/\r?\n/)[0] || '';
      var tabs = (firstLine.match(/\t/g) || []).length;
      var commas = (firstLine.match(/,/g) || []).length;
      delimiter = tabs > 0 && tabs >= commas ? '\t' : ',';
    }
    var rows = [];
    var row = [];
    var field = '';
    var quoted = false;
    for (var i = 0; i < s.length; i++) {
      var ch = s[i];
      if (quoted) {
        if (ch === '"') {
          if (s[i + 1] === '"') { field += '"'; i++; }
          else quoted = false;
        } else field += ch;
      } else if (ch === '"') {
        quoted = true;
      } else if (ch === delimiter) {
        row.push(field);
        field = '';
      } else if (ch === '\n') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
      } else if (ch !== '\r') {
        field += ch;
      }
    }
    row.push(field);
    if (row.length > 1 || row[0] !== '') rows.push(row);
    return rows;
  }

  return {
    readWorkbook: readWorkbook,
    readXlsWorkbook: readXlsWorkbook,
    loadSheetJS: loadSheetJS,
    writeWorkbook: writeWorkbook,
    readTableFile: readTableFile,
    htmlToRows: htmlToRows,
    decodeBytesText: decodeBytesText,
    parseDelimited: parseDelimited,
    colIndex: colIndex,
    colName: colName
  };
});
