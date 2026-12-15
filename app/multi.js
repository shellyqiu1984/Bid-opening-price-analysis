/*
 * 多标段计算：一次导入多个工作簿 / 多个分标，按分标独立设置评分方法与参数
 * 计算全部复用 batch-engine.js 的纯函数；Excel 读写复用 xlsx-lite.js
 */
(function () {
  'use strict';

  var E = window.BatchEngine;
  var X = window.XLSXLite;
  if (!E || !X) {
    document.body.insertAdjacentHTML('beforeend',
      '<div style="padding:30px">脚本加载失败，请确认 batch-engine.js 与 xlsx-lite.js 文件完整。</div>');
    return;
  }

  var PRESET_KEY = 'sgcc-multi/params/v1';
  var META_KEY = 'sgcc-multi/meta/v1';

  var state = {
    meta: { date: '', project: '', note: '' },
    defaults: { method: 'interval_amount', weight: 40, abnormalFactor: 1000, round2: true },
    records: [],
    watch: [],
    onlyWatch: false,
    marks: {},
    result: null,
    stale: false,
    expanded: {},
    editingId: null
  };

  var el = {};
  var seq = 0;

  /* ------------------------- 关注厂家 ------------------------- */

  var WATCH_KEY = 'sgcc-watch/v1';
  var WATCH_LEGACY = ['sgcc-batch/watch/v1', 'sgcc-multi/watch/v1'];

   function normName(s) {
    return String(s == null ? '' : s).replace(/[\s\u3000]+/g, '').toLowerCase();
  }

  /** 读取关注列表；旧的两个 key 会自动迁移过来，两页共用同一份 */
  function readWatch() {
    try {
      var raw = localStorage.getItem(WATCH_KEY);
      var data = raw ? JSON.parse(raw) : null;
      if (data && Array.isArray(data.list)) {
        return { list: data.list, only: !!data.only };
      }
      var merged = [];
      var only = false;
      WATCH_LEGACY.forEach(function (k) {
        try {
          var old = JSON.parse(localStorage.getItem(k) || 'null');
          if (!old) return;
          (old.list || []).forEach(function (n) {
            if (n && merged.indexOf(n) < 0) merged.push(n);
          });
          only = only || !!old.only;
        } catch (e) { }
      });
      if (merged.length || only) {
        var migrated = { list: merged, only: only };
        try { localStorage.setItem(WATCH_KEY, JSON.stringify(migrated)); } catch (e) { }
        return migrated;
      }
      return { list: [], only: false };
    } catch (e) { return { list: [], only: false }; }
  }
 function saveWatch() {
    try {
      localStorage.setItem(WATCH_KEY, JSON.stringify({ list: state.watch, only: state.onlyWatch }));
    } catch (e) { }
  }

  /** 关注词按“包含”匹配，支持只输入厂家名的一部分 */
  function matchesWatch(bidder) {
    if (!state.watch.length) return false;
    var name = normName(bidder);
    for (var i = 0; i < state.watch.length; i++) {
      var w = normName(state.watch[i]);
      if (w && name.indexOf(w) >= 0) return true;
    }
    return false;
  }

  function collectBidders() {
    var set = new Map();
    state.records.forEach(function (rec) {
      rec.rows.forEach(function (r) { if (r.bidder) set.set(r.bidder, 1); });
    });
    return Array.from(set.keys()).sort(function (a, b) { return a.localeCompare(b, 'zh-CN'); });
  }

  function refreshBidderList() {
    var dl = $('bidderList');
    if (!dl) return;
    var list = collectBidders().slice(0, 5000);
    dl.innerHTML = list.map(function (n) {
      return '<option value="' + esc(n) + '"></option>';
    }).join('');
  }

  function renderWatch() {
    var box = $('watchChips');
    if (!box) return;
    box.innerHTML = state.watch.length
      ? state.watch.map(function (n) {
        return '<span class="m-chip">' + esc(n) +
          '<button type="button" data-unwatch="' + esc(n) + '" title="移除">×</button></span>';
      }).join('')
      : '<span class="m-empty-note">还没有关注厂家</span>';
    var cb = $('onlyWatch');
    if (cb) cb.checked = !!state.onlyWatch;
  }

  function addWatchName(name) {
    var v = String(name == null ? '' : name).trim();
    if (!v) return;
    if (state.watch.indexOf(v) >= 0) { toast('已经在关注列表里了'); return; }
    state.watch.push(v);
    saveWatch();
    renderWatch();
    if (state.result) { renderSummary(); }
    toast('已关注：' + v);
  }

  function removeWatchName(name) {
    state.watch = state.watch.filter(function (x) { return x !== name; });
    saveWatch();
    renderWatch();
    if (state.result) { renderSummary(); }
  }

  /* ------------------------- 工具 ------------------------- */

  function $(id) { return document.getElementById(id); }

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function fmt(n, d) {
    if (n == null || !isFinite(n)) return '—';
    return Number(n).toFixed(d == null ? 2 : d);
  }

  function fmt6(n) { return fmt(n, 6); }

  function uid() { seq += 1; return 's' + seq + '_' + Math.random().toString(36).slice(2, 6); }

  function toast(msg, isErr) {
    var t = el.toast;
    t.textContent = msg;
    t.className = 'b-toast show' + (isErr ? ' err' : '');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(function () { t.className = 'b-toast'; }, 3200);
  }

  function meta(method) { return E.methodMeta(method); }

  function makeParams(method) {
    var base = E.METHOD_DEFAULTS[method] || {};
    var mm = E.methodMeta(method);
    return E.normalizeParams(Object.assign({}, base, {
      method: method,
      weight: state.defaults.weight,
      abnormalFactor: mm.rate ? mm.abnormal : state.defaults.abnormalFactor,
      round2: state.defaults.round2
    }));
  }

  function downloadBlob(bytes, filename) {
    var blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 300);
  }

  function safeName(s) {
    return String(s || '未命名').replace(/[\\/:*?"<>|\s]+/g, '_').slice(0, 60);
  }

  function stamp() {
    var d = new Date();
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return '' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes());
  }

  function groupByRows(rows, keyOf) {
    var map = new Map();
    rows.forEach(function (r) {
      var k = keyOf(r);
      if (!map.has(k)) map.set(k, []);
      map.get(k).push(r);
    });
    return map;
  }

  function recordPkgs(rec) {
    var set = [];
    rec.rows.forEach(function (r) {
      var p = r.pkg || '未分包';
      if (set.indexOf(p) < 0) set.push(p);
    });
    return set;
  }

  function recordStat(rec) {
    var mm = meta(rec.params.method);
    var lim = mm.rate ? rec.params.rateCap : rec.params.cap;
    var valid = 0;
    rec.rows.forEach(function (r) {
      var v = mm.rate ? (isFinite(r.rate) ? r.rate : r.price) : (isFinite(r.amount) ? r.amount : r.price);
      if (!isFinite(v) || v <= 0) return;
      if (lim > 0 && v > lim + 1e-9) return;      // 超最高限价/最高折扣率不计入有效
      valid += 1;
    });
    return { total: rec.rows.length, valid: valid, invalid: rec.rows.length - valid, pkgs: recordPkgs(rec).length };
  }

  /* ------------------------- 解析 ------------------------- */

  var HEAD_KEYS = [
    { key: 'section', re: /分标名称|分标|标段|标包名称/ },
    { key: 'pkg', re: /分包名称|分包|包号|标包|包名称/ },
    { key: 'bidder', re: /投标人名称|投标人|供应商|投标单位|单位名称|厂家名称|厂家/ },
    { key: 'price', re: /投标价格|投标报价|评标价|报价|价格|折扣率/ }
  ];

  function classifyHeader(value) {
    var s = String(value == null ? '' : value).replace(/\s+/g, '');
    if (!s) return '';
    // 编号类最先判，否则「分标编号」会抢走「分标名称」
    if (/分标编号|标段编号|标包编号|采购编号|招标编号|项目编号/.test(s)) return 'sectionCode';
    // 分包要最先判，否则「分包名称」会被当成投标人
    if (/分包|包号|标包|包名称/.test(s)) return 'pkg';
    if (/分标|标段/.test(s)) return 'section';
    if (/^(投标人|供应商|投标单位|厂家|厂商|公司|单位)?名称$/.test(s)) return 'bidder';
    if (/投标人|供应商|投标单位|厂家名称|生产厂家|厂商|公司名称|单位名称/.test(s)) return 'bidder';
    if (/投标价格|投标报价|评标价|报价|价格|金额|总价/.test(s)) return 'price';
    if (/折扣率|折扣|费率/.test(s)) return 'rate';
    return '';
  }

  function findHeader(rows) {
    var best = { index: -1, map: null, score: 0 };
    var limit = Math.min(15, rows.length);
    for (var i = 0; i < limit; i++) {
      var map = {};
      var score = 0;
      (rows[i] || []).forEach(function (cell, ci) {
        var key = classifyHeader(cell);
        if (key && map[key] === undefined) { map[key] = ci; score += 1; }
      });
      if (map.price === undefined && map.rate !== undefined) map.price = map.rate;
      if (map.bidder !== undefined && map.price !== undefined && score > best.score) {
        best = { index: i, map: map, score: score };
      }
    }
    return best;
  }

  /**
   * 没有表头时的列推断：找“能解析成正数的列”当报价、“最长中文文本列”当投标人，
   * 其余列里含“包”的当分包，首列当分标。
   */
  function guessColumns(rows) {
    for (var i = 0; i < Math.min(5, rows.length); i++) {
      var row = rows[i] || [];
      if (row.length < 3) continue;
      var priceCol = -1, bidderCol = -1, bidderLen = 0;
      for (var c = 0; c < row.length; c++) {
        var raw = row[c];
        var s = String(raw == null ? '' : raw).trim();
        if (!s) continue;
        if (priceCol < 0 && typeof raw === 'number' && isFinite(raw) && raw > 0) priceCol = c;
        else if (priceCol < 0 && /^\d[\d.,]*$/.test(s) && E.num(s) > 0) priceCol = c;
        if (s.length > bidderLen && /[\u4e00-\u9fa5]/.test(s)) { bidderLen = s.length; bidderCol = c; }
      }
      if (priceCol < 0 || bidderCol < 0 || bidderCol === priceCol) continue;
      var pkgCol = -1;
      for (var k = 1; k < row.length; k++) {
        if (k === bidderCol || k === priceCol) continue;
        if (/包|标段/.test(String(row[k] == null ? '' : row[k]))) { pkgCol = k; break; }
      }
      if (pkgCol < 0 && row.length >= 4) pkgCol = 1;
      var map = { section: 0, pkg: pkgCol, bidder: bidderCol, price: priceCol };
      return { index: i, map: map, score: 2 };
    }
    return { index: -1, map: null, score: 0 };
  }

  function parsePriceCell(value) {
    if (typeof value === 'number') return isFinite(value) && value > 0 ? value : NaN;
    var s = String(value == null ? '' : value).trim();
    if (!s) return NaN;
    if (/不开标|未开标|未报价|无报价|放弃|废标/.test(s)) return NaN;
    var n = E.num(s.replace(/万元|元|￥|¥|[（）()]/g, ''));
    return isFinite(n) && n > 0 ? n : NaN;
  }

  /** 解析一个工作表，按分标名称分组 */
  function parseSheet(sheet, fileName) {
    var rows = sheet.rows || [];
    var header = findHeader(rows);
    if (header.index < 0) header = guessColumns(rows);
    var map, start;
    if (header.index >= 0 && header.map && header.map.bidder !== undefined && header.map.price !== undefined) {
      map = header.map;
      start = header.index + 1;
    } else {
      map = { section: 0, pkg: 1, bidder: 2, price: 3 };
      start = 0;
    }

    // 折扣率列 / 价格列分开记，计算时按方法取
    var rateCol = map.rate;
    var priceCol = map.price;
    var onlyRate = (rateCol !== undefined && priceCol === rateCol);

    // 没有分标列时（如“序号/包号/名称/金额”），用文件名做分标名称
    var fileSection = String(fileName || '').replace(/\.(xlsx|xlsm|xls)$/i, '').trim();
    var hasSectionCol = map.section !== undefined && map.section !== null;

    var groups = new Map();
    var skipped = 0;
    var lastSection = '';
    var lastPkg = '';

    for (var i = start; i < rows.length; i++) {
      var row = rows[i] || [];
      var section = hasSectionCol ? String(row[map.section] == null ? '' : row[map.section]).trim() : '';
      if (!section && map.sectionCode !== undefined) {
        section = String(row[map.sectionCode] == null ? '' : row[map.sectionCode]).trim();
      }
      var pkg = String(row[map.pkg] == null ? '' : row[map.pkg]).trim();
      var bidder = String(row[map.bidder] == null ? '' : row[map.bidder]).trim();
      var rawPrice = row[map.price];

      if (!bidder && (rawPrice == null || rawPrice === '')) continue;
      if (!bidder || /^(投标人|供应商)/.test(bidder)) { skipped += 1; continue; }
      if (!section && lastSection) section = lastSection;
      if (!pkg && lastPkg) pkg = lastPkg;
      if (section) lastSection = section;
      if (pkg) lastPkg = pkg;
      section = section || fileSection || sheet.name || '未分标';
      pkg = pkg || '未分包';

      var amountVal = (!onlyRate && priceCol !== undefined) ? parsePriceCell(row[priceCol]) : NaN;
      var rateVal = rateCol !== undefined ? parsePriceCell(row[rateCol]) : NaN;
      var rowPrice = isFinite(amountVal) ? amountVal : (isFinite(rateVal) ? rateVal : parsePriceCell(rawPrice));

      if (!groups.has(section)) groups.set(section, []);
      groups.get(section).push({ pkg: pkg, bidder: bidder, price: rowPrice, amount: amountVal, rate: rateVal, raw: rawPrice });
    }

    var out = [];
    groups.forEach(function (list, section) {
      out.push({ section: section, rows: list, sourceFile: fileName, sheetName: sheet.name });
    });
    return { groups: out, skipped: skipped };
  }

  /* ------------------------- 导入 ------------------------- */

  async function handleFiles(files) {
    var list = Array.prototype.slice.call(files || []);
    if (!list.length) return;
    var added = 0, skipped = 0, dup = 0;

    for (var i = 0; i < list.length; i++) {
      var file = list[i];
      var isWeb = /\.(mhtml|mht|html?)$/i.test(file.name);
      if (!/\.xlsx$/i.test(file.name) && !isWeb) { toast('仅支持 .xlsx / .mhtml：' + file.name, true); continue; }
      var wb;
      try {
        if (isWeb) {
          var tableRows = X.readTableFile(new Uint8Array(await file.arrayBuffer()), file.name);
          if (!tableRows || tableRows.length < 2) throw new Error('网页里没有找到表格');
          wb = { sheets: [{ name: file.name.replace(/\.[^.]+$/, ''), rows: tableRows }] };
        } else {
          wb = await X.readWorkbook(new Uint8Array(await file.arrayBuffer()));
        }
      } catch (err) {
        console.error(err);
        toast('读取失败：' + file.name + '（' + err.message + '）', true);
        continue;
      }
      (wb.sheets || []).forEach(function (sheet) {
        var parsed = parseSheet(sheet, file.name);
        skipped += parsed.skipped;
        parsed.groups.forEach(function (g) {
          if (!g.rows.length) return;
          if (mergeRecord(g, file.name)) dup += 1;
          added += 1;
        });
      });
    }

    state.result = null;
    state.stale = false;
    el.resultCard.hidden = true;
    setExportEnabled(false);
    renderRecords();
    refreshBidderList();
    saveMeta();
    toast('已解析 ' + added + ' 个分标' + (skipped ? '，跳过 ' + skipped + ' 行' : '') + (dup ? '，' + dup + ' 个分标已合并' : ''));
  }

  /** 同名分标合并；返回 true 表示发生了合并 */
  function mergeRecord(group, fileName) {
    var exist = state.records.filter(function (r) { return r.section === group.section; })[0];
    if (exist) {
      group.rows.forEach(function (r) { exist.rows.push(r); });
      if (exist.sources.indexOf(fileName + ' / ' + group.sheetName) < 0) {
        exist.sources.push(fileName + ' / ' + group.sheetName);
      }
      return true;
    }
    var saved = readPreset().map[group.section];
    var method = (saved && E.METHOD_META[saved.params.method]) ? saved.params.method : state.defaults.method;
    var params = saved
      ? E.normalizeParams(Object.assign({}, saved.params, { method: method }))
      : makeParams(method);
    state.records.push({
      id: uid(),
      section: group.section,
      category: (saved && saved.category) || guessCategory(group.section),
      rows: group.rows,
      sources: [fileName + ' / ' + group.sheetName],
      params: params,
      pkgCaps: saved && saved.pkgCaps ? Object.assign({}, saved.pkgCaps) : {},
      status: 'idle'
    });
    return false;
  }

  /* ------------------------- 分标表 ------------------------- */

  function colKeys(method) {
    var kind = meta(method).kind;
    if (kind === 'curve') {
      return { lower: 'f1', upper: 'f2', float: 'downA', n1: null, n2: null, formula: false, floatKind: 'number' };
    }
    if (method === 'inner_mongolia') {
      return { lower: 'w1', upper: 'w2', float: 'imFloat', n1: 'n1', n2: 'n2', formula: false, floatKind: 'imfloat' };
    }
    return { lower: 'w1', upper: 'w2', float: 'cRate', n1: 'n1', n2: 'n2', formula: true, floatKind: 'number' };
  }

  function colTitles(method) {
    var kind = meta(method).kind;
    if (kind === 'curve') return { lower: 'F1', upper: 'F2', float: '下浮a(%)' };
    if (method === 'inner_mongolia') return { lower: '下限(%)含本数', upper: '上限(%)含本数', float: '浮动系数' };
    if (method === 'composite') return { lower: 'a(%)', upper: 'b(%)', float: 'C(%)' };
    return { lower: 'W1(%)', upper: 'W2(%)', float: 'C(%)' };
  }

  var IM_OPTIONS = [-3, -2.5, -2, -1.5, -1, -0.5, 0.5, 1, 1.5, 2];

  function methodOptions(selected) {
    return E.METHOD_KEYS.map(function (k) {
      return '<option value="' + k + '"' + (k === selected ? ' selected' : '') + '>' + esc(E.METHOD_META[k].short) + '</option>';
    }).join('');
  }

  function floatCell(rec) {
    var keys = colKeys(rec.params.method);
    if (keys.floatKind === 'imfloat') {
      return '<select data-id="' + rec.id + '" data-field="imFloat">' + IM_OPTIONS.map(function (v) {
        return '<option value="' + v + '"' + (Number(rec.params.imFloat) === v ? ' selected' : '') + '>' +
          (v > 0 ? '+' : '') + v + '%</option>';
      }).join('') + '</select>';
    }
    return '<input type="number" step="0.01" data-id="' + rec.id + '" data-field="' + keys.float + '" value="' + rec.params[keys.float] + '">';
  }

  function renderRecords() {
    if (!state.records.length) {
      el.recordsCard.hidden = true;
      el.recordsBody.innerHTML = '';
      el.importHint.hidden = false;
      el.calcAll.disabled = true;
      setExportEnabled(false);
      return;
    }
    el.recordsCard.hidden = false;
    el.importHint.hidden = true;

    var rowsHtml = state.records.map(function (rec) {
      var keys = colKeys(rec.params.method);
      var titles = colTitles(rec.params.method);
      var stat = recordStat(rec);
      var capCount = Object.keys(rec.pkgCaps).filter(function (k) { return rec.pkgCaps[k] > 0; }).length;

      var formula = keys.formula
        ? '<select data-id="' + rec.id + '" data-field="floatDir">' +
          '<option value="minus"' + (rec.params.floatDir === 'minus' ? ' selected' : '') + '>1−C</option>' +
          '<option value="plus"' + (rec.params.floatDir === 'plus' ? ' selected' : '') + '>1+C</option></select>'
        : '<span class="m-muted">—</span>';

      var n1Cell = keys.n1
        ? '<input type="number" step="0.01" data-id="' + rec.id + '" data-field="n1" value="' + rec.params.n1 + '">'
        : '<span class="m-muted">—</span>';
      var n2Cell = keys.n2
        ? '<input type="number" step="0.01" data-id="' + rec.id + '" data-field="n2" value="' + rec.params.n2 + '">'
        : '<span class="m-muted">—</span>';

      var statusCls = rec.status === 'ok' ? 'ok' : (rec.status === 'warn' ? 'warn' : (rec.status === 'err' ? 'err' : 'idle'));
      var statusText = rec.status === 'ok' ? '已计算' : (rec.status === 'warn' ? '部分包异常' : (rec.status === 'err' ? '无有效报价' : '待处理'));

      return '<tr data-id="' + rec.id + '">'
        + '<td class="m-sec"><div class="m-secname">' + esc(rec.section) + '</div></td>'
        + '<td class="m-cat"><input type="text" class="m-catinput" data-id="' + rec.id + '" data-field="category" value="' + esc(rec.category || '') + '" title="按物资类别分开导出"></td>'
        + '<td><div class="m-src" title="' + esc(rec.sources.join('\n')) + '">' + esc(rec.sources[0] || '') + '</div></td>'
        + '<td class="num">' + stat.pkgs + '</td>'
        + '<td class="num">' + stat.total + '</td>'
        + '<td class="num">' + stat.valid + '</td>'
        + '<td><select class="m-method" data-id="' + rec.id + '" data-field="method">' + methodOptions(rec.params.method) + '</select></td>'
        + '<td class="num" title="' + titles.lower + '"><input type="number" step="0.01" data-id="' + rec.id + '" data-field="' + keys.lower + '" value="' + rec.params[keys.lower] + '"></td>'
        + '<td class="num" title="' + titles.upper + '"><input type="number" step="0.01" data-id="' + rec.id + '" data-field="' + keys.upper + '" value="' + rec.params[keys.upper] + '"></td>'
        + '<td class="num" title="' + titles.float + '">' + floatCell(rec) + '</td>'
        + '<td>' + formula + '</td>'
        + '<td class="num">' + n1Cell + '</td>'
        + '<td class="num">' + n2Cell + '</td>'
        + '<td class="num"><input type="number" step="0.01" data-id="' + rec.id + '" data-field="' + (meta(rec.params.method).rate ? 'rateCap' : 'cap') + '" value="' + (meta(rec.params.method).rate ? rec.params.rateCap : rec.params.cap) + '"></td>'
        + '<td><button class="m-linkbtn" type="button" data-caps="' + rec.id + '">' + (capCount ? capCount + ' 个已设' : '填写') + '</button></td>'
        + '<td><span class="m-status ' + statusCls + '">' + statusText + '</span></td>'
        + '<td class="m-op"><button class="m-linkbtn" type="button" data-edit="' + rec.id + '">参数</button>'
        + '<button class="m-del" type="button" data-del="' + rec.id + '">移除</button></td>'
        + '</tr>';
    }).join('');

    el.recordsBody.innerHTML = rowsHtml;

    var sumRows = 0, sumValid = 0, sumPkgs = 0;
    state.records.forEach(function (r) {
      var s = recordStat(r);
      sumRows += s.total;
      sumValid += s.valid;
      sumPkgs += s.pkgs;
    });
    el.recordsSub.textContent = state.records.length + ' 个分标 · ' + sumPkgs + ' 个分包 · ' + sumRows + ' 家投标人';
    el.recordsSum.textContent = '合计 ' + state.records.length + ' 个分标 / ' + sumPkgs + ' 个分包 / ' +
      sumRows + ' 行，其中报价有效 ' + sumValid + ' 行';
    el.calcAll.disabled = !state.records.length;
    setExportEnabled(!!state.result && !state.stale);
    el.staleBanner.hidden = !state.stale;
    updatePresetButtons();
  }

  function findRecord(id) {
    return state.records.filter(function (r) { return r.id === id; })[0];
  }

  function onTableChange(e) {
    var node = e.target.closest('[data-id]');
    if (!node) return;
    var rec = findRecord(node.getAttribute('data-id'));
    if (!rec) return;
    var field = node.getAttribute('data-field');
    var value = node.value;

    if (field === 'method') {
      var newMethod = value;
      var old = rec.params;
      var next = makeParams(newMethod);
      // 尽量保留可复用的同名字段
      Object.keys(next).forEach(function (k) {
        if (k !== 'method' && old[k] !== undefined && /^(w1|w2|n1|n2|cap|rateCap|weight|abnormalFactor|round2)$/.test(k)) {
          next[k] = old[k];
        }
      });
      next.method = newMethod;
      rec.params = E.normalizeParams(next);
      renderRecords();
      markStale();
      return;
    }

    if (field === 'category') {
      rec.category = value.trim() || guessCategory(rec.section);
      markStale();
      return;
    }

    if (field === 'floatDir') rec.params.floatDir = value;
    else if (field === 'imFloat') rec.params.imFloat = E.num(value);
    else rec.params[field] = E.num(value);

    if (/^(cap|rateCap)$/.test(field)) rec.params[field] = Math.max(0, rec.params[field]);
    markStale();
    updateRowSum();
  }

  function updateRowSum() {
    var sumRows = 0, sumValid = 0, sumPkgs = 0;
    state.records.forEach(function (r) {
      var s = recordStat(r);
      sumRows += s.total; sumValid += s.valid; sumPkgs += s.pkgs;
    });
    el.recordsSum.textContent = '合计 ' + state.records.length + ' 个分标 / ' + sumPkgs + ' 个分包 / ' +
      sumRows + ' 行，其中报价有效 ' + sumValid + ' 行';
  }

  function setExportEnabled(flag) {
    el.exportAll.disabled = !flag;
    if (el.exportMerged) el.exportMerged.disabled = !flag;
  }

  function markStale() {
    if (!state.result) return;
    state.stale = true;
    el.staleBanner.hidden = false;
    setExportEnabled(false);
  }

  /* ------------------------- 参数对话框 ------------------------- */

  function openParamDialog(rec) {
    state.editingId = rec.id;
    var p = rec.params;
    var mm = meta(p.method);

    el.paramTitle.textContent = '分标参数 · ' + rec.section;
    $('qSection').value = rec.section;
    $('qMethod').innerHTML = methodOptions(p.method);
    $('qMethod').value = p.method;

    var keys = colKeys(p.method);
    $('qLowerLabel').textContent = keys.lower === 'f1' ? '区间下限比例 F1' : (p.method === 'inner_mongolia' ? '区间下限(%)（含本数）' : (p.method === 'composite' ? '区间下限系数 a(%)' : '区间下限系数 W1(%)'));
    $('qUpperLabel').textContent = keys.upper === 'f2' ? '区间上限比例 F2' : (p.method === 'inner_mongolia' ? '区间上限(%)（含本数）' : (p.method === 'composite' ? '区间上限系数 b(%)' : '区间上限系数 W2(%)'));
    $('qLower').value = p[keys.lower];
    $('qUpper').value = p[keys.upper];
    $('qPowN').value = p.powN;
    $('qPowM').value = p.powM;

    $('qFloatLabel').textContent = p.method === 'inner_mongolia' ? '浮动系数（抽取档位）'
      : (mm.kind === 'curve' ? '下浮比例 a(%)' : '基准价浮动系数 C(%)');
    $('qFloat').value = p[keys.float];
    $('qFloatHint').textContent = p.method === 'inner_mongolia' ? '−3%～+2%，0.5% 一档' : '正数表示下浮（曲线法为下浮比例）';

    $('qDir').value = p.floatDir;
    $('qN1').value = p.n1;
    $('qN2').value = p.n2;
    $('qN1Label').textContent = p.method === 'inner_mongolia' ? 'N1（每高 1% 扣分）'
      : (p.method === 'composite' ? 'n1（每高 1% 扣分）' : 'n1（每高 1% 扣分）');
    $('qN2Label').textContent = p.method === 'inner_mongolia' ? 'N2（每低 1% 扣分）' : 'n2（每低 1% 扣分）';
    $('qCapLabel').textContent = mm.rate ? '最高折扣率（100 不限制）'
      : ('最高投标价（' + mm.unit + '，0 不限制）');
    $('qCap').value = mm.rate ? p.rateCap : p.cap;
    $('qWeightLabel').textContent = mm.weightPoints ? '价格权值（满分）' : '价格权重(%)';
    $('qWeight').value = p.weight;
    $('qAbnormal').value = p.abnormalFactor;

    syncDialogFields(p.method);
    renderPkgCaps(rec);
    if (typeof el.paramDialog.showModal === 'function') el.paramDialog.showModal();
    else el.paramDialog.setAttribute('open', 'open');
  }

  function syncDialogFields(method) {
    var kind = meta(method).kind;
    document.querySelectorAll('#paramGrid [data-q="curve"]').forEach(function (n) {
      n.hidden = kind !== 'curve';
    });
    document.querySelectorAll('#paramGrid [data-q="dir"]').forEach(function (n) {
      n.hidden = kind === 'curve' || method === 'inner_mongolia';
    });
  }

  function renderPkgCaps(rec) {
    var pkgs = recordPkgs(rec);
    el.pkgCapsList.innerHTML = pkgs.map(function (pkg) {
      var v = rec.pkgCaps[pkg];
      return '<label class="m-pkggap"><span title="' + esc(pkg) + '">' + esc(pkg) + '</span>'
        + '<input type="number" step="0.01" data-pkgcap="' + esc(pkg) + '" value="' + (v == null ? '' : v) + '" placeholder="不限"></label>';
    }).join('');
  }

  function saveParamDialog() {
    var rec = findRecord(state.editingId);
    if (!rec) { closeParamDialog(); return; }
    var method = $('qMethod').value;
    var keys = colKeys(method);
    var mm = meta(method);
    var p = E.normalizeParams({
      method: method,
      w1: $('qLower').value,
      w2: $('qUpper').value,
      f1: $('qLower').value,
      f2: $('qUpper').value,
      powN: $('qPowN').value,
      powM: $('qPowM').value,
      cRate: $('qFloat').value,
      downA: $('qFloat').value,
      imFloat: $('qFloat').value,
      floatDir: $('qDir').value,
      n1: $('qN1').value,
      n2: $('qN2').value,
      cap: mm.rate ? rec.params.cap : $('qCap').value,
      rateCap: mm.rate ? $('qCap').value : rec.params.rateCap,
      weight: $('qWeight').value,
      abnormalFactor: mm.rate ? mm.abnormal : $('qAbnormal').value,
      round2: state.defaults.round2
    });
    var oldSection = rec.section;
    var newSection = $('qSection').value.trim() || rec.section;
    // 物资类别若是自动推断的，跟着分标名称一起更新
    if (!rec.category || rec.category === guessCategory(oldSection)) rec.category = guessCategory(newSection);
    rec.section = newSection;
    rec.params = p;

    var caps = {};
    el.pkgCapsList.querySelectorAll('[data-pkgcap]').forEach(function (input) {
      var v = E.num(input.value);
      if (isFinite(v) && v > 0) caps[input.getAttribute('data-pkgcap')] = v;
    });
    rec.pkgCaps = caps;

    closeParamDialog();
    renderRecords();
    markStale();
    toast('已更新「' + rec.section + '」参数');
  }

  function closeParamDialog() {
    state.editingId = null;
    if (typeof el.paramDialog.close === 'function') el.paramDialog.close();
    else el.paramDialog.removeAttribute('open');
  }

  /* ------------------------- 计算 ------------------------- */

  function calculate() {
    if (!state.records.length) { toast('请先导入开标记录', true); return; }
    el.calcAll.disabled = true;
    el.calcAll.textContent = '计算中…';

    setTimeout(function () {
      try {
        var t0 = Date.now();
        var results = state.records.map(computeRecord);
        state.result = { records: results, at: Date.now(), ms: Date.now() - t0 };
        state.stale = false;
        state.expanded = {};
        results.forEach(function (r) { if (r.error) return; state.expanded[r.id] = true; });
        el.resultCard.hidden = false;
        renderSummary();
        setExportEnabled(true);
        el.staleBanner.hidden = true;
        var badCount = results.filter(function (r) { return r.pkgs.some(function (p) { return !p.baseOk; }); }).length;
        toast('计算完成：' + results.length + ' 个分标 · ' + results.reduce(function (a, r) { return a + r.pkgs.length; }, 0) +
          ' 个分包' + (badCount ? '，' + badCount + ' 个分标存在异常包' : '') + '（' + (Date.now() - t0) + ' ms）');
        var top = el.resultCard.getBoundingClientRect().top + window.scrollY - 70;
        window.scrollTo({ top: top, behavior: 'smooth' });
      } catch (err) {
        console.error(err);
        toast('计算失败：' + (err.message || err), true);
      } finally {
        el.calcAll.disabled = false;
        el.calcAll.textContent = '批量计算';
      }
    }, 30);
  }

  function computeRecord(rec) {
    var groups = groupByRows(rec.rows, function (r) { return r.pkg || '未分包'; });
    var mm = meta(rec.params.method);
    var pkgs = [];
    var totals = { count: 0, valid: 0, invalid: 0 };

    groups.forEach(function (list, pkgName) {
      var perPkgCap = rec.pkgCaps[pkgName];
      var params = Object.assign({}, rec.params);
      if (perPkgCap != null && perPkgCap > 0) {
        if (mm.rate) params.rateCap = perPkgCap; else params.cap = perPkgCap;
      }
      var rows = list.map(function (r) {
        var v = mm.rate
          ? (isFinite(r.rate) ? r.rate : r.amount)
          : (isFinite(r.amount) ? r.amount : r.rate);
        if (!isFinite(v)) v = r.price;
        return { bidder: r.bidder, price: v, section: rec.section, packageName: pkgName };
      });
      var pkgResult = E.computePackage(rows, params, { section: rec.section, packageName: pkgName });
      pkgResult.capUsed = mm.rate ? params.rateCap : params.cap;
      pkgs.push(pkgResult);
      totals.count += pkgResult.count;
      totals.valid += pkgResult.validCount;
      totals.invalid += pkgResult.invalidCount;
    });

    // 统一按包号排序（包1、包2、…、包10），与导入顺序无关
    pkgs.sort(function (a, b) { return E.comparePackageNames(a.packageName, b.packageName); });

    var bases = pkgs.filter(function (p) { return p.baseOk; }).map(function (p) { return p.base; });
    var bad = pkgs.filter(function (p) { return !p.baseOk; }).length;
    rec.status = !pkgs.length ? 'err' : (bad ? (bad === pkgs.length ? 'err' : 'warn') : 'ok');

    return {
      id: rec.id,
      section: rec.section,
      params: rec.params,
      methodName: mm.name,
      unit: mm.unit,
      rangeUsed: mm.kind === 'composite',
      pkgs: pkgs,
      totals: totals,
      baseMin: bases.length ? Math.min.apply(null, bases) : null,
      baseMax: bases.length ? Math.max.apply(null, bases) : null,
      badCount: bad,
      error: pkgs.length ? null : '该分标没有可计算的分包'
    };
  }

  /* ------------------------- 结果 ------------------------- */

  function renderSummary() {
    if (!state.result) return;
    var rs = state.result.records;
    var totPkgs = 0, totBidders = 0, totValid = 0;
    rs.forEach(function (r) {
      totPkgs += r.pkgs.length;
      totBidders += r.totals.count;
      totValid += r.totals.valid;
    });
    el.resultSub.textContent = rs.length + ' 个分标 · ' + totPkgs + ' 个分包 · ' + totBidders +
      ' 家投标人（有效 ' + totValid + '）· 耗时 ' + state.result.ms + ' ms';

    el.summaryBody.innerHTML = rs.map(function (r) {
      var unit = r.unit;
      var baseText = r.baseMin == null ? '—'
        : (Math.abs(r.baseMax - r.baseMin) < 1e-9 ? fmt6(r.baseMin) : fmt6(r.baseMin) + ' ~ ' + fmt6(r.baseMax));
      var winners = r.pkgs.filter(function (p) { return p.winner; })
        .slice(0, 3)
        .map(function (p) { return esc(p.packageName) + '：' + esc(p.winner.bidder); })
        .join('；');
      if (r.pkgs.filter(function (p) { return p.winner; }).length > 3) winners += ' …';
      var sumHl = r.pkgs.some(function (p) { return p.winner && matchesWatch(p.winner.bidder); });
      return '<tr data-id="' + r.id + '"' + (sumHl ? ' class="hl"' : '') + '>'
        + '<td><div class="m-secname">' + esc(r.section) + '</div></td>'
        + '<td><span class="m-method-tag">' + esc(r.methodName) + '</span></td>'
        + '<td class="num">' + r.pkgs.length + '</td>'
        + '<td class="num">' + r.totals.count + '</td>'
        + '<td class="num">' + r.totals.valid + '</td>'
        + '<td class="num">' + baseText + (unit === '%' ? '%' : ' ' + unit) + '</td>'
        + '<td>' + (winners || '<span class="m-status err">无有效投标人</span>') + '</td>'
        + '</tr>';
    }).join('');

    renderDetails();
  }

  /** 分包汇总说明行（与单表计算页口径一致） */
  function pkgSummaryLine(r, p) {
    var mm = E.methodMeta(r.params.method);
    var u = mm.unit;
    var rng = '[<b>' + fmt6(p.range.lo) + '</b>, <b>' + fmt6(p.range.hi) + '</b>]' + (mm.rate ? '%' : u);
    if (mm.kind === 'interval') {
      return '初评合格 <b>' + p.validCount + '</b> 家（' + p.bracket + ' 档）'
        + ' · 去极值 <b>' + p.cutHigh + '</b> 高 / <b>' + p.cutLow + '</b> 低'
        + ' · 剩余 <b>' + p.poolCount + '</b> 家'
        + ' · 区间 ' + rng + ' 内 <b>' + p.effectiveCount + '</b> 家'
        + (p.fallback ? ' <span class="warn">（区间内为 0，取剩余全部）</span>' : '');
    }
    if (mm.kind === 'curve') {
      return '有效报价 <b>' + p.validCount + '</b> 家（不按人数去极值） · 有效区间 ' + rng
        + ' 内 <b>' + p.effectiveCount + '</b> 家'
        + (p.fallback ? ' <span class="warn">（区间内无报价，A2 退化为 A1）</span>' : '');
    }
    if (r.params.method === 'composite') {
      if (!p.range.used) return '进入详评 <b>' + p.validCount + '</b> 家 · <b>M ≤ 5</b>，直接取全部报价算术平均值';
      return '进入详评 <b>' + p.validCount + '</b> 家（M &gt; 5） · 区间1 ' + rng + ' 内 <b>' + p.effectiveCount + '</b> 家'
        + (p.effectiveCount ? '' : ' <span class="warn">（区间1 内无报价，取全部均值 A3）</span>');
    }
    return '有效报价 <b>' + p.validCount + '</b> 家 · 区间 ' + rng + '（<b>含本数</b>）内 <b>' + p.effectiveCount + '</b> 家';
  }

  /** 单个分包的完整明细（指标卡 + 汇总行 + 明细表，样式与单表计算页一致） */
  function pkgTableHtml(r, p) {
    var mm = E.methodMeta(r.params.method);
    var unit = r.unit;
    var showPct = mm.showPercent !== false;
    var key = r.id + '|' + p.packageName;
    var markedId = state.marks[key];

    var pkgRows = state.onlyWatch
      ? p.rows.filter(function (row) { return matchesWatch(row.bidder); })
      : p.rows;

    var tdNum = function (html) { return '<td class="num">' + html + '</td>'; };
    var td = function (html) { return '<td>' + html + '</td>'; };

    var rows = pkgRows.map(function (row) {
      var hl = matchesWatch(row.bidder);
      var markCell = '—';
      if (row.valid) {
        var marked = markedId === row.id;
        markCell = '<button class="b-mark-btn' + (marked ? ' on' : '') + '" type="button" data-mark="' + esc(row.id) +
          '" data-markkey="' + esc(key) + '">' + (marked ? '已标记' : '设为中标') + '</button>';
      }

      if (!row.valid || row.rank == null) {
        var bad = [td('—'), td(markCell), td(esc(row.bidder)), tdNum(fmt6(row.price)), tdNum('—'),
          td('<span class="b-tag bad">' + esc(row.reason || '不参与排名') + '</span>')];
        if (showPct) bad.push(tdNum('—'));
        bad.push(tdNum('—'));
        return '<tr class="invalid' + (hl ? ' hl' : '') + '">' + bad.join('') + '</tr>';
      }

      var eff = row.effective
        ? '<span class="b-tag ok">是</span>'
        : '<span class="b-tag muted">否</span>';
      var cells = [
        td('<span class="b-rank r' + (row.rank <= 3 ? row.rank : '') + '">' + row.rank + '</span>'),
        td(markCell),
        td(esc(row.bidder)),
        tdNum(fmt6(row.price)),
        '<td class="num b-dev ' + (row.dev > 0 ? 'up' : 'down') + '">' + (row.dev == null ? '—' : (row.dev * 100).toFixed(2) + '%') + '</td>',
        td(eff)
      ];
      if (showPct) cells.push(tdNum(fmt(row.priceScore)));
      cells.push('<td class="num b-score">' + fmt(row.finalScore) + '</td>');

      var rowCls = [];
      if (row.rank === 1) rowCls.push('winner');
      if (hl) rowCls.push('hl');
      return '<tr' + (rowCls.length ? ' class="' + rowCls.join(' ') + '"' : '') + '>' + cells.join('') + '</tr>';
    }).join('');

    var headCells = [
      '<th style="width:76px">得分排名</th>',
      '<th style="width:96px">标记</th>',
      '<th>投标人名称</th>',
      '<th class="num" style="width:150px">' + (mm.rate ? '折扣率(%)' : '投标价格(' + unit + ')') + '</th>',
      '<th class="num" style="width:92px">偏差率</th>',
      '<th style="width:100px">' + (mm.kind === 'interval' ? '有效投标人' : '区间内') + '</th>'
    ];
    if (showPct) headCells.push('<th class="num" style="width:124px">价格分(百分制)</th>');
    headCells.push('<th class="num" style="width:110px">' + (mm.weightPoints ? '经济标得分' : '最终得分') + '</th>');

    var metrics = '<div class="b-pkg-metrics">'
      + '<div class="b-pkg-metric"><span>基准价(' + (mm.rate ? '%' : unit) + ')</span><b>' + (p.baseOk ? fmt6(p.base) : '—') + '</b></div>'
      + '<div class="b-pkg-metric"><span>浮动说明</span><b>' + esc(E.describeC(r.params)) + '</b></div>'
      + '<div class="b-pkg-metric"><span>有效投标人数</span><b>' + p.effectiveCount + '</b></div>'
      + '<div class="b-pkg-metric"><span>' + mm.labelA1 + ' / ' + mm.labelA2 + '</span><b>' + fmt6(p.a1) + ' / ' + fmt6(p.a2) + '</b></div>'
      + '</div>';

    return metrics
      + '<div class="b-pkg-summary">' + pkgSummaryLine(r, p) + '</div>'
      + '<div class="b-result-wrap"><table class="b-result-table">'
      + '<thead><tr>' + headCells.join('') + '</tr></thead>'
      + '<tbody>' + rows + '</tbody></table></div>';
  }
  /** 展开某个分包时才渲染明细，避免一次生成几万行 */
  function ensurePkgRendered(sub) {
    if (!sub || !sub.open) return;
    var body = sub.querySelector('[data-body]');
    if (!body || body.getAttribute('data-rendered') === '1') return;
    var ri = Number(sub.getAttribute('data-ridx'));
    var pi = Number(sub.getAttribute('data-pidx'));
    var rec = state.result && state.result.records[ri];
    if (!rec || !rec.pkgs[pi]) return;
    body.innerHTML = pkgTableHtml(rec, rec.pkgs[pi]);
    body.setAttribute('data-rendered', '1');
  }

  function renderDetails() {
    if (!state.result) return;
    el.detailList.innerHTML = state.result.records.map(function (r, ridx) {
      var open = !!state.expanded[r.id];
      var head = '<summary><b>' + esc(r.section) + '</b>'
        + '<span class="m-method-tag">' + esc(r.methodName) + '</span>'
        + '<span>' + r.pkgs.length + ' 个分包 · ' + r.totals.count + ' 家 · 有效 ' + r.totals.valid + '</span>'
        + (r.badCount ? '<span class="m-status err">' + r.badCount + ' 个包异常</span>' : '<span class="m-status ok">正常</span>')
        + '</summary>';

      var body = r.pkgs.map(function (p, pidx) {
        if (state.onlyWatch && !p.rows.some(function (row) { return matchesWatch(row.bidder); })) return '';
        var unit = r.unit;
        return '<details class="m-pkg-sub" data-ridx="' + ridx + '" data-pidx="' + pidx + '">'
          + '<summary>'
          + '<span class="m-sub-name">分包 <b>' + esc(p.packageName) + '</b></span>'
          + '<span>投标 <b>' + p.count + '</b> 家 · 有效 <b>' + p.validCount + '</b></span>'
          + '<span>基准价 <b>' + (p.baseOk ? fmt6(p.base) : '—') + '</b>' + (unit === '%' ? '%' : ' ' + unit) + '</span>'
          + '<span>区间内 <b>' + p.effectiveCount + '</b> 家</span>'
          + (p.capUsed > 0 ? '<span>限价 <b>' + fmt6(p.capUsed) + '</b></span>' : '')
          + (p.winner ? '<span class="win">第一名 <b>' + esc(p.winner.bidder) + '</b></span>' : '<span class="m-status err">无有效投标人</span>')
          + '</summary>'
          + '<div class="m-pkg-body" data-body="1"></div>'
          + '</details>';
      }).join('');

      return '<details class="m-pkg-block" data-id="' + r.id + '"' + (open ? ' open' : '') + '>' + head
        + '<div class="m-pkg-body">' + (body || '<div class="m-hint">该分标下没有匹配的分包</div>') + '</div></details>';
    }).join('');
  }

  /* ------------------------- 导出 ------------------------- */

  /** 包汇总里只显示 C 值（曲线法显示下浮 a，内蒙古显示浮动系数） */
  function cText(p) {
    var mm = meta(p.method);
    if (mm.kind === 'curve') return '下浮a=' + p.downA + '%';
    if (p.method === 'inner_mongolia') return '系数=' + p.imFloat + '%';
    return 'C=' + p.cRate + '%';
  }

  function paramText(p) {
    var mm = meta(p.method);
    if (mm.kind === 'curve') {
      return 'F1=' + p.f1 + '，F2=' + p.f2 + '，下浮a=' + p.downA + '%，n=' + p.powN + '，m=' + p.powM +
        '，' + (mm.rate ? '最高折扣率=' + p.rateCap + '%' : '最高投标价=' + p.cap) + '，权重=' + p.weight + '%';
    }
    if (p.method === 'inner_mongolia') {
      return '区间=' + p.w1 + '%～' + p.w2 + '%（含本数），浮动系数=' + p.imFloat + '%' +
        '，N1=' + p.n1 + '，N2=' + p.n2 + '，最高投标价=' + p.cap + '，价格权值=' + p.weight;
    }
    var head = p.method === 'composite' ? 'a=' + p.w1 + '%，b=' + p.w2 + '%' : 'W1=' + p.w1 + '%，W2=' + p.w2 + '%';
    return head + '，C=' + p.cRate + '%，' + (p.floatDir === 'minus' ? '1−C' : '1+C') +
      '，n1=' + p.n1 + '，n2=' + p.n2 + '，' + (mm.rate ? '最高折扣率=' + p.rateCap + '%' : '最高投标价=' + p.cap) +
      '，权重=' + p.weight + '%';
  }

  function pkgSheet(result, pkg) {
    var mm = meta(result.params.method);
    var unit = mm.unit;
    var rows = [
      ['项目名称', state.meta.project || '未命名项目'],
      ['开标日期', state.meta.date || ''],
      ['分标名称', result.section],
      ['分包名称', pkg.packageName],
      ['评分方法', mm.name],
      ['计算参数', paramText(result.params)],
      ['浮动说明', E.describeC(result.params)],
      ['有效投标人数', pkg.validCount],
      ['区间内家数', pkg.effectiveCount],
      [mm.labelA1 + '(' + unit + ')', pkg.baseOk ? pkg.a1 : ''],
      [mm.labelA2 + '(' + unit + ')', pkg.baseOk ? pkg.a2 : ''],
      ['基准价(' + unit + ')', pkg.baseOk ? E.round(pkg.base, 6) : ''],
      [],
      ['序号', '分标名称', '投标人名称', '报价(' + unit + ')', '偏差率(%)', '有效投标人',
        mm.showPercent === false ? '经济标得分' : '价格分(百分制)', '最终得分', '得分排名', '备注']
    ];
    pkg.rows.forEach(function (r, ri) {
      var line = [
        ri + 1,
        result.section,
        r.bidder,
        r.price,
        r.dev == null ? '' : E.round(r.dev * 100, 2),
        r.valid ? (r.effective ? '是' : '否') : '',
        r.valid ? (mm.showPercent === false ? r.finalScore : r.priceScore) : '',
        r.valid ? r.finalScore : '',
        r.rank == null ? '' : r.rank,
        r.reason || ''
      ];
      if (matchesWatch(r.bidder)) {
        line = line.map(function (v) { return { v: v, fill: 'yellow' }; });
      }
      rows.push(line);
    });
    return rows;
  }

  /* 导出表格的列宽与居中设置（参考用户调整后的版式） */
  var SUM_CENTER = [0, 1, 2, 3, 4, 5, 6];
  var SUM_WIDTHS = { 0: 10, 1: 40, 2: 12, 3: 12, 4: 10, 5: 12, 6: 12, 7: 18, 8: 10, 9: 26, 10: 10 };
  var WATCH_CENTER = [0, 1, 2, 3, 8, 9, 10, 11];
  var WATCH_WIDTHS = { 0: 10, 1: 34, 2: 26, 3: 12, 4: 28, 5: 14, 6: 20, 7: 11, 8: 10, 9: 10, 10: 7, 11: 14 };
  var DETAIL_WIDTHS = { 0: 14, 1: 40, 2: 36, 3: 16, 4: 11, 5: 12, 6: 16, 7: 10, 8: 8, 9: 14 };

  /** 在二维数组中找表头所在行（首列等于指定文字），找不到返回 0 */
  function findHeaderRow(rows, firstCell) {
    for (var i = 0; i < rows.length; i++) {
      if (String((rows[i] || [])[0] || '') === firstCell) return i;
    }
    return 0;
  }

  function exportSheetName(section, pkg, used) {
    var suffix = '-' + pkg;
    var base = suffix.length >= 30 ? section.slice(0, 30 - suffix.length) : section;
    var name = (base + suffix).slice(0, 31);
    name = name.replace(/[\[\]:*?\/\\]/g, '_') || 'Sheet';
    var n = name, i = 2;
    while (used[name]) { name = (n.slice(0, 28) + '_' + i).slice(0, 31); i += 1; }
    used[name] = true;
    return name;
  }

  /** 按物资类别猜分标所属物资：去掉末尾“-地区”后缀（如 10kV架空绝缘导线-北京 → 10kV架空绝缘导线） */
  function guessCategory(section) {
    var s = String(section == null ? '' : section).trim();
    if (!s) return '未分类';
    var cut = s.replace(/[-－—][^-－—]*$/, '').trim();
    return cut || s;
  }

  /** 组装一个工作簿（包汇总 + 每个分包一张明细表） */
  function buildExportWorkbook(records) {
    var used = { '包汇总': true, '关注厂家': true };
    var summary = [
      ['项目名称', state.meta.project || '未命名项目'],
      ['开标日期', state.meta.date || ''],
      ['备注', state.meta.note || ''],
      ['导出时间', new Date().toLocaleString('zh-CN', { hour12: false })],
      [],
      ['序号', '分标名称', '分包名称', 'C值', '投标人数', '有效投标人', '区间内家数',
        '基准价', '最高得分', '第一名', '限价']
    ];
    var firstParams = records.length ? records[0].params : null;
    var firstMM = firstParams ? E.methodMeta(firstParams.method) : null;
    var sheetNameByIdx = {};
    var watchRows = firstParams ? [
      ['项目名称', state.meta.project || '未命名项目'],
      ['开标日期', state.meta.date || ''],
      ['评分方法', firstMM.name],
      ['浮动说明', E.describeC(firstParams)],
      [firstMM.weightPoints ? '价格权值' : '价格权重',
        firstParams.weight + (firstMM.weightPoints ? ' 分' : '%')],
      ['最高限值', firstMM.rate ? '最高折扣率 ' + firstParams.rateCap + '%'
        : '最高投标价 ' + firstParams.cap + ' ' + firstMM.unit],
      []
    ] : [];
    watchRows.push(['序号', '关注厂家', '分标名称', '分包名称', '投标人名称', '报价', '基准价', '偏差率(%)', '价格分(百分制)', '最终得分', '得分排名', '排名', '有效投标人', '备注']);
    var watchIdx = 0;
    var idx = 0;
    var sheets = [];
    records.forEach(function (r) {
      var rec = findRecord(r.id);
      var cat = rec && rec.category ? rec.category : guessCategory(r.section);
      r.pkgs.forEach(function (p) {
        idx += 1;
        var winnerName = p.winner ? p.winner.bidder : '';
        var winnerCell = matchesWatch(winnerName)
          ? { v: winnerName, fill: 'yellow' }
          : winnerName;
        summary.push([
          idx, r.section, p.packageName, cText(r.params),
          p.count, p.validCount, p.effectiveCount,
          p.baseOk ? E.round(p.base, 6) : '', p.winner ? p.winner.finalScore : '',
          winnerCell, p.capUsed > 0 ? p.capUsed : ''
        ]);

        p.rows.forEach(function (row, rIdx) {
          if (!matchesWatch(row.bidder)) return;
          var term = state.watch.filter(function (w) {
            return String(row.bidder).toLowerCase().indexOf(String(w).trim().toLowerCase()) >= 0;
          })[0] || row.bidder;
          watchIdx += 1;
          var wline = [
            watchIdx, term, r.section, p.packageName, row.bidder,
            row.price, p.baseOk ? E.round(p.base, 6) : '',
            row.dev == null ? '' : E.round(row.dev * 100, 2),
            row.valid ? row.priceScore : '',
            row.valid ? row.finalScore : '',
            row.rank == null ? '' : row.rank,
            rIdx + 1,
            p.validCount,
            row.reason || ''
          ];
          watchRows.push(wline.map(function (v) { return { v: v, fill: 'yellow' }; }));
        });

        var pkgRowsOut = pkgSheet(r, p);
        var sname = exportSheetName(r.section, p.packageName, used);
        sheetNameByIdx[idx] = sname;
        sheets.push(withBackLink({ name: sname, rows: pkgRowsOut, headerRow: findHeaderRow(pkgRowsOut, '序号'), freeze: 0, excelTable: true, centerCols: [0, 1, 5, 6, 7, 8], rowHeight: 20 }));
      });
    });
    // 关注厂家两张表紧跟包汇总，方便打印
    var hr = findHeaderRow(summary, '序号');
    var summaryLinks = [];
    Object.keys(sheetNameByIdx).forEach(function (k) {
      var rowNo = hr + 2 + (Number(k) - 1);            // 表头下一行开始
      summaryLinks.push({ ref: 'C' + rowNo, location: "'" + sheetNameByIdx[k] + "'!A1" });
    });
    var head = [{ name: '包汇总', rows: summary, headerRow: hr, centerCols: SUM_CENTER, rowHeight: 20, hyperlinks: summaryLinks }];
    if (watchRows.length > 1) head.push(withBackLink({ name: '关注厂家', rows: watchRows, headerRow: findHeaderRow(watchRows, '序号'), centerCols: WATCH_CENTER, rowHeight: 20 }));
    return { bytes: X.writeWorkbook(head.concat(sheets)), count: idx };
  }

  /** 工作表名去重（多表导出时用） */
  function uniqueSheetName(name, used) {
    var base = String(name || 'Sheet').slice(0, 31);
    var n = base, i = 2;
    while (used[n]) { var tail = '_' + i; n = base.slice(0, 31 - tail.length) + tail; i += 1; }
    used[n] = 1;
    return n;
  }

  /** 在表格首行加「返回包汇总」链接 */
  function withBackLink(sheet) {
    var rows = sheet.rows || [];
    var hr = sheet.headerRow;
    sheet.rows = [['🔙 返回包汇总']].concat(rows);
    if (typeof hr === 'number' && hr >= 0) sheet.headerRow = hr + 1;
    sheet.hyperlinks = (sheet.hyperlinks || []).concat([
      { ref: 'A1', location: "'包汇总'!A1", display: '🔙 返回包汇总' }
    ]);
    return sheet;
  }

  /** 按物资类别分别导出：一个物资一个工作簿 */
  function exportByCategory() {
    if (!state.result || state.stale) { toast('请先计算并确保参数未变更', true); return; }
    try {
      var groups = new Map();
      state.result.records.forEach(function (r) {
        var rec = findRecord(r.id);
        var cat = String((rec && rec.category) || guessCategory(r.section)).trim() || '未分类';
        if (!groups.has(cat)) groups.set(cat, []);
        groups.get(cat).push(r);
      });

      var list = Array.from(groups.entries());
      var project = safeName(state.meta.project || '未命名项目').slice(0, 20);
      var planned = [];

      list.forEach(function (entry, i) {
        var catName = entry[0];
        var recs = entry[1];
        var pkgCount = recs.reduce(function (a, r) { return a + r.pkgs.length; }, 0);
        planned.push(catName + '（' + pkgCount + ' 包）');
        setTimeout(function () {
          try {
            var wb = buildExportWorkbook(recs);
            downloadBlob(wb.bytes, safeName(catName).slice(0, 30) + '_' + project + '_' + stamp() + '.xlsx');
          } catch (err) {
            console.error(err);
            toast('「' + catName + '」导出失败：' + err.message, true);
          }
        }, i * 600);
      });

      var head = planned.slice(0, 4).join('、') + (planned.length > 4 ? ' 等' : '');
      toast('正在导出 ' + list.length + ' 个物资类别：' + head);
    } catch (err) {
      console.error(err);
      toast('导出失败：' + err.message, true);
    }
  }

  /** 合并导出：所有分标一个工作簿 */
  function exportMerged() {
    if (!state.result || state.stale) { toast('请先计算并确保参数未变更', true); return; }
    try {
      var wb = buildExportWorkbook(state.result.records);
      downloadBlob(wb.bytes, '多标段计算_' + safeName(state.meta.project).slice(0, 24) + '_' + stamp() + '.xlsx');
      toast('已合并导出 ' + wb.count + ' 个分包（含汇总表）');
    } catch (err) {
      console.error(err);
      toast('导出失败：' + err.message, true);
    }
  }

  /* ------------------------- 参数方案 ------------------------- */

  function readPreset() {
    try {
      var raw = localStorage.getItem(PRESET_KEY);
      if (!raw) return { map: {} };
      var data = JSON.parse(raw);
      if (!data || data.version !== 1 || !data.map) return { map: {} };
      return data;
    } catch (err) { return { map: {} }; }
  }

  function savePreset() {
    if (!state.records.length) { toast('没有可保存的分标', true); return; }
    var map = {};
    state.records.forEach(function (r) {
      map[r.section] = { params: r.params, pkgCaps: r.pkgCaps, category: r.category };
    });
    try {
      localStorage.setItem(PRESET_KEY, JSON.stringify({
        version: 1, savedAt: new Date().toISOString(), map: map
      }));
    } catch (err) {
      toast('保存失败：' + err.message, true);
      return;
    }
    updatePresetButtons();
    toast('已保存 ' + state.records.length + ' 个分标的参数方案');
  }

  function loadPreset() {
    var preset = readPreset();
    var hit = 0;
    state.records.forEach(function (r) {
      var saved = preset.map[r.section];
      if (!saved) return;
      r.params = E.normalizeParams(saved.params);
      r.pkgCaps = Object.assign({}, saved.pkgCaps || {});
      if (saved.category) r.category = saved.category;
      hit += 1;
    });
    renderRecords();
    markStale();
    toast(hit ? '已套用 ' + hit + ' 个分标的参数方案' : '没有匹配的已保存方案', !hit);
  }

  function updatePresetButtons() {
    var preset = readPreset();
    var n = Object.keys(preset.map).length;
    el.loadPreset.disabled = !n;
    el.loadPreset.title = n ? '已保存 ' + n + ' 个分标（' + new Date(preset.savedAt || Date.now()).toLocaleString('zh-CN', { hour12: false }) + '）' : '暂无保存方案';
  }

  /* ------------------------- 元信息 ------------------------- */

  function saveMeta() {
    state.meta.date = $('mDate').value;
    state.meta.project = $('mProject').value;
    state.meta.note = $('mNote').value;
    try {
      localStorage.setItem(META_KEY, JSON.stringify(state.meta));
    } catch (err) { /* ignore */ }
  }

  function loadMeta() {
    try {
      var raw = localStorage.getItem(META_KEY);
      if (!raw) return;
      var m = JSON.parse(raw);
      state.meta = { date: m.date || '', project: m.project || '', note: m.note || '' };
    } catch (err) { /* ignore */ }
  }

  /* ------------------------- 初始化 ------------------------- */

  function init() {
    el.toast = $('toast');
    el.recordsCard = $('recordsCard');
    el.recordsBody = $('recordsBody');
    el.recordsSub = $('recordsSub');
    el.recordsSum = $('recordsSum');
    el.importHint = $('importHint');
    el.calcAll = $('calcAll');
    el.exportAll = $('exportAll');
    el.exportMerged = $('exportMerged');
    el.resultCard = $('resultCard');
    el.resultSub = $('resultSub');
    el.summaryBody = $('summaryBody');
    el.detailList = $('detailList');
    el.staleBanner = $('staleBanner');
    el.paramDialog = $('paramDialog');
    el.paramTitle = $('paramTitle');
    el.pkgCapsList = $('pkgCapsList');
    el.loadPreset = $('loadPreset');
    el.fileInput = $('fileInput');

    $('mMethod').innerHTML = E.METHOD_KEYS.map(function (k) {
      return '<option value="' + k + '">' + esc(E.METHOD_META[k].short) + '</option>';
    }).join('');

    loadMeta();
    var savedWatch = readWatch();
    state.watch = savedWatch.list;
    state.onlyWatch = savedWatch.only;
    renderWatch();
    $('mDate').value = state.meta.date;
    $('mProject').value = state.meta.project;
    $('mNote').value = state.meta.note;
    $('mWeight').value = state.defaults.weight;
    $('mAbnormal').value = state.defaults.abnormalFactor;
    $('mRound').checked = state.defaults.round2;
    $('mMethod').value = state.defaults.method;

    bindEvents();
    renderRecords();
    updatePresetButtons();
  }

  function bindEvents() {
    $('pickFiles').addEventListener('click', function () { el.fileInput.click(); });
    el.fileInput.addEventListener('change', function () {
      handleFiles(el.fileInput.files).finally(function () { el.fileInput.value = ''; });
    });

    $('clearAll').addEventListener('click', function () {
      if (!state.records.length) return;
      if (!confirm('确定清空已解析的 ' + state.records.length + ' 个分标？')) return;
      state.records = [];
      state.result = null;
      state.stale = false;
      el.resultCard.hidden = true;
      renderRecords();
      toast('已清空');
    });

    ['mDate', 'mProject', 'mNote'].forEach(function (id) {
      $(id).addEventListener('input', saveMeta);
      $(id).addEventListener('change', saveMeta);
    });

    $('mMethod').addEventListener('change', function () {
      state.defaults.method = $('mMethod').value;
      $('mMethodHint').textContent = '新导入的分标默认使用：' + meta(state.defaults.method).name;
    });
    $('mWeight').addEventListener('input', function () {
      state.defaults.weight = E.num($('mWeight').value);
      if (!isFinite(state.defaults.weight)) state.defaults.weight = 40;
      $('mWeightLabel').textContent = state.defaults.method === 'inner_mongolia'
        ? '默认价格权值(满分)' : '默认价格权重(%)';
    });
    $('mAbnormal').addEventListener('input', function () {
      var v = E.num($('mAbnormal').value);
      state.defaults.abnormalFactor = isFinite(v) && v >= 1 ? v : 1000;
    });
    $('mRound').addEventListener('change', function () {
      state.defaults.round2 = $('mRound').checked;
    });

    el.recordsBody.addEventListener('change', onTableChange);
    el.recordsBody.addEventListener('click', function (e) {
      var del = e.target.closest('[data-del]');
      if (del) {
        var id = del.getAttribute('data-del');
        state.records = state.records.filter(function (r) { return r.id !== id; });
        state.result = null;
        el.resultCard.hidden = true;
        renderRecords();
        toast('已移除该分标');
        return;
      }
      var edit = e.target.closest('[data-edit]');
      if (edit) { openParamDialog(findRecord(edit.getAttribute('data-edit'))); return; }
      var caps = e.target.closest('[data-caps]');
      if (caps) { openParamDialog(findRecord(caps.getAttribute('data-caps'))); return; }
    });

    $('applyAll').addEventListener('click', function () {
      if (!state.records.length) { toast('没有分标可应用', true); return; }
      var method = state.defaults.method;
      state.records.forEach(function (r) {
        var next = makeParams(method);
        next.cap = r.params.cap;
        next.n1 = r.params.n1;
        next.n2 = r.params.n2;
        r.params = E.normalizeParams(next);
      });
      renderRecords();
      markStale();
      toast('已把「' + meta(method).name + '」应用到 ' + state.records.length + ' 个分标');
    });

    // 关注厂家
    $('addWatch').addEventListener('click', function () {
      addWatchName($('watchInput').value);
      $('watchInput').value = '';
    });
    $('watchInput').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        addWatchName($('watchInput').value);
        $('watchInput').value = '';
      }
    });
    $('clearWatch').addEventListener('click', function () {
      state.watch = [];
      saveWatch();
      renderWatch();
      if (state.result) renderSummary();
      toast('已清空关注厂家');
    });
    $('onlyWatch').addEventListener('change', function () {
      state.onlyWatch = $('onlyWatch').checked;
      saveWatch();
      if (state.result) renderDetails();
    });
    $('watchChips').addEventListener('click', function (e) {
      var btn = e.target.closest('[data-unwatch]');
      if (btn) removeWatchName(btn.getAttribute('data-unwatch'));
    });

    $('savePreset').addEventListener('click', savePreset);

    el.loadPreset.addEventListener('click', loadPreset);

    el.calcAll.addEventListener('click', calculate);
    el.exportAll.addEventListener('click', exportByCategory);
    el.exportMerged.addEventListener('click', exportMerged);

    $('expandAll').addEventListener('click', function () {
      if (!state.result) return;
      state.result.records.forEach(function (r) { state.expanded[r.id] = true; });
      renderDetails();
    });
    $('collapseAll').addEventListener('click', function () {
      state.expanded = {};
      renderDetails();
    });

    el.detailList.addEventListener('click', function (e) {
      var markBtn = e.target.closest('[data-mark]');
      if (markBtn) {
        e.preventDefault();
        e.stopPropagation();
        var mk = markBtn.getAttribute('data-markkey');
        var rid = markBtn.getAttribute('data-mark');
        if (state.marks[mk] === rid) delete state.marks[mk];
        else state.marks[mk] = rid;
        var on = state.marks[mk] === rid;
        if (markBtn.classList) markBtn.classList.toggle('on', on);
        markBtn.textContent = on ? '已标记' : '设为中标';
        return;
      }
      var sub = e.target.closest('details.m-pkg-sub');
      if (sub) {
        // 展开分包时才渲染该包的完整明细
        setTimeout(function () { ensurePkgRendered(sub); }, 0);
        return;
      }
      var det = e.target.closest('details[data-id]');
      if (!det) return;
      // 交给浏览器处理展开，同时记录状态
      setTimeout(function () {
        state.expanded[det.getAttribute('data-id')] = det.open;
      }, 0);
    });

    // 参数对话框
    $('paramOk').addEventListener('click', saveParamDialog);
    $('paramCancel').addEventListener('click', closeParamDialog);
    $('paramClose').addEventListener('click', closeParamDialog);
    el.paramDialog.addEventListener('click', function (e) {
      if (e.target === el.paramDialog) closeParamDialog();
    });
    $('qMethod').addEventListener('change', function () {
      var rec = findRecord(state.editingId);
      if (!rec) return;
      var m = $('qMethod').value;
      var next = makeParams(m);
      $('qLower').value = next[colKeys(m).lower];
      $('qUpper').value = next[colKeys(m).upper];
      $('qPowN').value = next.powN;
      $('qPowM').value = next.powM;
      $('qFloat').value = next[colKeys(m).float];
      syncDialogFields(m);
      var keys = colKeys(m);
      $('qLowerLabel').textContent = keys.lower === 'f1' ? '区间下限比例 F1'
        : (m === 'inner_mongolia' ? '区间下限(%)（含本数）' : (m === 'composite' ? '区间下限系数 a(%)' : '区间下限系数 W1(%)'));
      $('qUpperLabel').textContent = keys.upper === 'f2' ? '区间上限比例 F2'
        : (m === 'inner_mongolia' ? '区间上限(%)（含本数）' : (m === 'composite' ? '区间上限系数 b(%)' : '区间上限系数 W2(%)'));
      $('qFloatLabel').textContent = m === 'inner_mongolia' ? '浮动系数（抽取档位）'
        : (meta(m).kind === 'curve' ? '下浮比例 a(%)' : '基准价浮动系数 C(%)');
      $('qCapLabel').textContent = meta(m).rate ? '最高折扣率（100 不限制）' : ('最高投标价（' + meta(m).unit + '，0 不限制）');
      $('qWeightLabel').textContent = meta(m).weightPoints ? '价格权值（满分）' : '价格权重(%)';
    });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();

