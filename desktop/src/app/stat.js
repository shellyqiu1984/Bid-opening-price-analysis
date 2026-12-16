(function () {
  'use strict';

  var E = window.BatchEngine;
  var X = window.XLSXLite;
  var P = window.ParseCommon;
  if (!E || !X || !P) {
    document.body.insertAdjacentHTML('beforeend',
      '<div style="padding:30px">脚本加载失败，请确认 batch-engine.js、xlsx-lite.js 与 parse-common.js 文件完整。</div>');
    return;
  }

  function $(id) { return document.getElementById(id); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function fmt6(n) {
    if (n == null || n === '' || !isFinite(n)) return '—';
    return String(E.round(n, 6));
  }
  var toastTimer = null;
  function toast(msg) {
    var t = $('toast');
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.hidden = true; }, 2600);
  }

  var state = { list: [], stat: [], meta: { project: '', code: '' } };

  /* ------------------------- 表头识别 ------------------------- */
  function kindOf(s) {
    var t = String(s == null ? '' : s).replace(/\s+/g, '');
    if (!t) return '';
    if (/分标编号|标段编号|标包编号|采购编号/.test(t)) return 'code';
    if (/推荐的中标候选人|中标候选人|中标人|中标单位|中标厂家|中标供应商|投标人名称|投标人/.test(t)) return 'bidder';
    if (/分包|包号|标包/.test(t)) return 'pkg';
    if (/排序|名次|排名/.test(t)) return 'rank';
    if (/分配金额|分配价|实际中标|实际金额|中标金额/.test(t)) return 'alloc';
    if (/投标报价|投标价格|中标价|中标金额|报价|价格|金额/.test(t)) return 'price';
    if (/分标名称|标段名称|分标|标段/.test(t)) return 'section';
    return '';
  }

  function findHeader(rows) {
    for (var i = 0; i < Math.min(rows.length, 30); i++) {
      var map = {};
      (rows[i] || []).forEach(function (cell, ci) {
        var k = kindOf(cell);
        if (k && map[k] === undefined) map[k] = ci;
      });
      if (map.price === undefined && map.alloc !== undefined) map.price = map.alloc;
      if (map.bidder !== undefined && map.price !== undefined) return { index: i, map: map };
    }
    return { index: -1, map: {} };
  }

  function parseWinners(rows) {
    var h = findHeader(rows);
    var out = [];
    var headerRow = h.index >= 0 ? (rows[h.index] || []) : [];
    var priceUnit = h.map && h.map.price !== undefined ? P.headerUnit(headerRow[h.map.price]) : '';
    var allocUnit = h.map && h.map.alloc !== undefined ? P.headerUnit(headerRow[h.map.alloc]) : '';
    if (h.index < 0) {
      // 无表头：按 PDF 固定列序「编号/名称/包号/候选人/排序/报价」
      rows.forEach(function (r) {
        if (!r || r.length < 6) return;
        var price = P.parsePrice(r[5], {});
        var bidder = String(r[3] == null ? '' : r[3]).trim();
        if (!bidder || !isFinite(price) || price <= 0) return;
        out.push({ code: r[0], section: r[1], pkg: r[2], bidder: bidder, price: price, rank: String(r[4] == null ? '' : r[4]).trim() });
      });
      return out;
    }
    var m = h.map;
    var lastSection = '';
    var lastPkg = '';
    for (var i = h.index + 1; i < rows.length; i++) {
      var r = rows[i] || [];
      var bidder = String(r[m.bidder] == null ? '' : r[m.bidder]).trim();
      var price = P.parsePrice(r[m.price], { unit: priceUnit });
      if (!bidder || /^(中标|推荐|投标人|供应商|合计)/.test(bidder)) continue;
      if (!isFinite(price) || price <= 0) continue;
      var section = m.section !== undefined ? String(r[m.section] == null ? '' : r[m.section]).trim() : '';
      var pkg = m.pkg !== undefined ? String(r[m.pkg] == null ? '' : r[m.pkg]).trim() : '';
      if (!section && lastSection) section = lastSection;
      if (!pkg && lastPkg) pkg = lastPkg;
      if (section) lastSection = section;
      if (pkg) lastPkg = pkg;
      var alloc = m.alloc !== undefined ? P.parsePrice(r[m.alloc], { unit: allocUnit }) : NaN;
      out.push({
        code: m.code !== undefined ? String(r[m.code] == null ? '' : r[m.code]).trim() : '',
        section: section,
        pkg: pkg,
        bidder: bidder,
        price: price,
        alloc: isFinite(alloc) && alloc > 0 ? alloc : null,
        rank: m.rank !== undefined ? String(r[m.rank] == null ? '' : r[m.rank]).trim() : ''
      });
    }
    return out;
  }

  /* ------------------------- 文件读取 ------------------------- */
  function readRows(file) {
    var name = String(file.name || '').toLowerCase();
    if (/\.pdf$/.test(name)) {
      return file.arrayBuffer().then(function (buf) {
        return window.PdfTable.readAll(buf).then(function (res) { return { rows: res.rows, lines: res.lines, records: res.records }; });
      });
    }
    if (/\.(xlsx|xls)$/.test(name)) {
      return file.arrayBuffer().then(function (buf) {
        var input = new Uint8Array(buf);
        var read = /\.xls$/.test(name) ? X.readXlsWorkbook(input) : X.readWorkbook(input);
        return read.then(function (wb) {
          var rows = [];
          (wb.sheets || []).forEach(function (s) { rows = rows.concat(s.rows || []); });
          return rows;
        });
      });
    }
    if (/\.(csv|txt)$/.test(name)) {
      return file.arrayBuffer().then(function (buf) { return X.parseDelimited(X.decodeBytesText(new Uint8Array(buf))); });
    }
    if (/\.(mhtml|mht|html?)$/.test(name)) {
      return file.arrayBuffer().then(function (buf) { return X.readTableFile(new Uint8Array(buf), name); });
    }
    return Promise.reject(new Error('仅支持 .pdf / .xlsx / .xls / .csv / .mhtml'));
  }

  /* ------------------------- 项目名称 / 招标编号 ------------------------- */
  function parseProjectInfo(lines, fileName) {
    var text = (lines || []).join('\n');
    var m = text.match(/招标编号[:：]?\s*([A-Za-z0-9\u4e00-\u9fa5\-\/\.]+)/);
    var code = m ? m[1].replace(/[）)]+$/, '') : '';

    var project = '';
    var pubIdx = -1;
    for (var i = 0; i < lines.length; i++) {
      if (/推荐的中标候选人公示|中标候选人公示/.test(lines[i])) { pubIdx = i; break; }
    }
    var start = -1;
    var end = pubIdx >= 0 ? pubIdx : Math.min(lines.length, 12);
    for (var j = end - 1; j >= 0; j--) {
      if (lines[j].indexOf('国家电网有限公司') >= 0) { start = j; break; }
      if (end - j > 8) break;
    }
    if (start >= 0) {
      project = lines.slice(start, end).join('')
        .replace(/推荐的中标候选人公示/g, '')
        .replace(/\s+/g, '')
        .trim();
    }
    if (!project) project = String(fileName || '').replace(/\.[^.]+$/, '');
    return { project: project, code: code };
  }

  /* ------------------------- 统计 ------------------------- */
  function buildStat(list) {
    var map = {};
    list.forEach(function (w) {
      var rk = P.rankNumber(w.rank);
      if (rk && rk > 1) return;              // 只统计第 1 名（实际中标）
      var key = String(w.bidder || '').trim();
      if (!key) return;
      var s = map[key];
      if (!s) { s = { name: key, count: 0, amount: 0, pkgs: [] }; map[key] = s; }
      s.count += 1;
      // 中标清单带「分配金额」时按分配金额统计；否则用投标报价
      s.amount += Number(isFinite(w.alloc) && w.alloc > 0 ? w.alloc : w.price) || 0;
      s.pkgs.push((w.section ? w.section + ' ' : '') + (w.pkg || ''));
    });
    return Object.keys(map).map(function (k) { return map[k]; }).sort(function (a, b) {
      if (b.amount !== a.amount) return b.amount - a.amount;
      return b.count - a.count;
    });
  }

  function renderMeta() {
    var box = $('statMeta');
    if (!box) return;
    var m = state.meta || { project: '', code: '' };
    if (!m.project && !m.code) { box.hidden = true; return; }
    box.hidden = false;
    box.innerHTML = '<span class="w-meta-item">项目名称：<b>' + esc(m.project || '—') + '</b></span>' +
      '<span class="w-meta-item">招标编号：<b>' + esc(m.code || '—') + '</b></span>';
  }

  function render() {
    var stat = state.stat;
    var totalAmount = stat.reduce(function (a, s) { return a + s.amount; }, 0);
    var totalCount = stat.reduce(function (a, s) { return a + s.count; }, 0);
    $('mPkg').textContent = totalCount;
    $('mBidder').textContent = stat.length;
    $('mAmount').textContent = fmt6(totalAmount);
    $('statMetrics').hidden = stat.length === 0;
    $('statWrap').hidden = stat.length === 0;
    $('statBody2').innerHTML = stat.map(function (s, i) {
      return '<tr><td class="num">' + (i + 1) + '</td><td>' + esc(s.name) + '</td><td class="num">' + s.count +
        '</td><td class="num">' + fmt6(s.amount) + '</td><td class="num">' +
        (s.count ? fmt6(s.amount / s.count) : '—') + '</td></tr>';
    }).join('');
  }

  /* ------------------------- 导入 / 导出 ------------------------- */
  function handleFile(file) {
    if (!file) return;
    $('statStatus').textContent = '正在解析 ' + file.name + ' …';
    readRows(file).then(function (res) {
      var rows = (res && res.rows) || res || [];
      var list = (res && res.records && res.records.length) ? res.records : parseWinners(rows);
      if (!list.length) throw new Error('没识别到中标行，请确认文件包含「分标名称 / 包号 / 中标候选人 / 投标报价」');
      state.list = list;
      state.stat = buildStat(list);
      state.meta = parseProjectInfo((res && res.lines) || [], file.name);
      renderMeta();
      var secs = {};
      list.forEach(function (w) { if (w.section) secs[w.section] = 1; });
      var pkgSet = {};
      list.forEach(function (w) {
        if (w.rank && P.rankNumber(w.rank) > 1) return;
        pkgSet[(w.section || '') + '|' + (w.pkg || '')] = 1;
      });
      var pkgCount = Object.keys(pkgSet).length || list.length;
      var allocCount = list.filter(function (w) {
        var rk = w.rank ? P.rankNumber(w.rank) : 0;
        return (!rk || rk <= 1) && w.alloc != null && w.alloc > 0;
      }).length;
      $('statStatus').textContent = '已导入 ' + list.length + ' 条 · ' + pkgCount + ' 个包 · ' +
        Object.keys(secs).length + ' 个分标' + (allocCount ? ' · ' + allocCount + ' 条使用分配金额' : '') + ' · ' + file.name;
      $('statExport').disabled = false;
      render();
      toast('已统计 ' + state.stat.length + ' 家中标厂家');
    }).catch(function (err) {
      $('statStatus').textContent = '解析失败：' + err.message;
      toast('解析失败：' + err.message);
    });
  }

  function exportExcel() {
    if (!state.stat.length) { toast('还没有统计数据'); return; }
    var rows = [
      ['项目名称', state.meta.project || ''],
      ['招标编号', state.meta.code || ''],
      [],
      ['序号', '中标候选人名称', '中标包数', '中标总金额(万元)', '平均每包金额']
    ];
    state.stat.forEach(function (s, i) {
      rows.push([i + 1, s.name, s.count, E.round(s.amount, 6), s.count ? E.round(s.amount / s.count, 6) : '']);
    });
    var total = state.stat.reduce(function (a, s) { return a + s.amount; }, 0);
    var count = state.stat.reduce(function (a, s) { return a + s.count; }, 0);
    rows.push(['', '合计', count, E.round(total, 6), '']);

    var bytes = X.writeWorkbook([{
      name: '中标结果统计',
      rows: rows,
      headerRow: 3,
      centerCols: [0, 2, 3, 4],
      rowHeight: 20,
      wrapRows: [0],
      rowHeights: { 0: 44, 1: 22 }
    }]);
    var blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    var d = new Date();
    var stamp = d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0') +
      '_' + String(d.getHours()).padStart(2, '0') + String(d.getMinutes()).padStart(2, '0');
    a.href = url;
    function safe(s) { return String(s == null ? '' : s).replace(/[\\\/:*?""<>|]/g, '_').replace(/\s+/g, '').slice(0, 60); }
    var baseName = [safe(state.meta.code), safe(state.meta.project)].filter(Boolean).join('_') || '中标结果统计';
    a.download = baseName + '_' + stamp + '.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    toast('已导出中标结果统计');
  }

  function init() {
    $('statPick').addEventListener('click', function () { $('statFile').click(); });
    $('statFile').addEventListener('change', function () { handleFile(this.files[0]); this.value = ''; });
    $('statClear').addEventListener('click', function () {
      state.list = [];
      state.stat = [];
      $('statStatus').textContent = '尚未导入文件';
      $('statExport').disabled = true;
      render();
    });
    $('statExport').addEventListener('click', exportExcel);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
