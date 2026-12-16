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
  function fmt6(n) { return (n == null || n === '' || !isFinite(n)) ? '—' : String(E.round(n, 6)); }
  function pct(v) { return (v == null || !isFinite(v)) ? '—' : (v * 100).toFixed(2) + '%'; }
  function norm(s) { return String(s == null ? '' : s).toLowerCase().replace(/[\s\u3000（）()_\-—–]/g, ''); }
  function pkgKey(p) { return String(p || '').replace(/[\s\u3000]/g, '').replace(/^第/, ''); }
  function categoryOf(section) {
    var s = String(section || '');
    var m = s.match(/^(.*?)-\S+$/);
    return m ? m[1] : s;
  }
  var toastTimer = null;
  function toast(msg) {
    var t = $('toast');
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.hidden = true; }, 2600);
  }

  /* ------------------------- 关注厂家 ------------------------- */
  var WATCH_KEY = 'sgcc-watch/v1';
  var WATCH_LEGACY = ['sgcc-batch/watch/v1', 'sgcc-multi/watch/v1'];
  var state = {
    watch: [], win: [], meta: { project: '', code: '' },
    analysis: [], files: [], result: null
  };

  function readWatch() {
    try {
      var raw = localStorage.getItem(WATCH_KEY);
      var data = raw ? JSON.parse(raw) : null;
      if (data && Array.isArray(data.list)) return data.list;
      var merged = [];
      WATCH_LEGACY.forEach(function (k) {
        try {
          var old = JSON.parse(localStorage.getItem(k) || 'null');
          if (old && Array.isArray(old.list)) old.list.forEach(function (n) { if (n && merged.indexOf(n) < 0) merged.push(n); });
        } catch (e) { }
      });
      if (merged.length) localStorage.setItem(WATCH_KEY, JSON.stringify({ list: merged, only: false }));
      return merged;
    } catch (e) { return []; }
  }
  function saveWatch() {
    try { localStorage.setItem(WATCH_KEY, JSON.stringify({ list: state.watch, only: false })); } catch (e) { }
  }
  function matchesWatch(bidder) {
    var name = norm(bidder);
    for (var i = 0; i < state.watch.length; i++) {
      if (name.indexOf(norm(state.watch[i])) >= 0) return true;
    }
    return false;
  }

  /* ------------------------- 中标结果解析 ------------------------- */
  function kindOf(s) {
    var t = String(s == null ? '' : s).replace(/\s+/g, '');
    if (!t) return '';
    if (/分标编号|标段编号|标包编号|采购编号|招标编号/.test(t)) return 'code';
    if (/推荐的中标候选人|中标候选人|中标人|中标单位|中标厂家|中标供应商|投标人名称|投标人/.test(t)) return 'bidder';
    if (/分包|包号|标包/.test(t)) return 'pkg';
    if (/排序|名次|排名/.test(t)) return 'rank';
    if (/分配金额|分配价|实际中标|实际金额|中标金额/.test(t)) return 'alloc';
    if (/投标报价|投标价格|中标价|中标金额|报价|价格|金额/.test(t)) return 'price';
    if (/分标名称|标段名称|分标|标段/.test(t)) return 'section';
    return '';
  }
  function findWinHeader(rows) {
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
  function parseWinRows(rows) {
    var h = findWinHeader(rows);
    var out = [];
    var headerRow = h.index >= 0 ? (rows[h.index] || []) : [];
    var priceUnit = (h.index >= 0 && h.map && h.map.price !== undefined)
      ? P.headerUnit(headerRow[h.map.price]) : '';
    if (h.index < 0) {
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
      // 中标清单常把分标/分包做成合并单元格，Excel 读出来只有首行有值，向下沿用
      if (!section && lastSection) section = lastSection;
      if (!pkg && lastPkg) pkg = lastPkg;
      if (section) lastSection = section;
      if (pkg) lastPkg = pkg;
      out.push({
        code: m.code !== undefined ? String(r[m.code] == null ? '' : r[m.code]).trim() : '',
        section: section,
        pkg: pkg,
        bidder: bidder,
        price: price,
        rank: m.rank !== undefined ? String(r[m.rank] == null ? '' : r[m.rank]).trim() : ''
      });
    }
    return out;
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
      project = lines.slice(start, end).join('').replace(/推荐的中标候选人公示/g, '').replace(/\s+/g, '').trim();
    }
    if (!project) project = String(fileName || '').replace(/\.[^.]+$/, '');
    return { project: project, code: code };
  }

  /* ------------------------- 开标分析表解析 ------------------------- */
  function parseAnalysisSheets(sheets) {
    var out = [];
    (sheets || []).forEach(function (sh) {
      var rows = sh.rows || [];
      var hi = -1;
      for (var i = 0; i < Math.min(rows.length, 40); i++) {
        var r0 = (rows[i] || []).map(function (c) { return String(c == null ? '' : c).replace(/\s+/g, ''); });
        var hasBid = r0.some(function (v) { return /投标人名称|供应商名称/.test(v); });
        var hasRank = r0.some(function (v) { return /^排名$|^序号$|^名次$/.test(v); });
        if (hasBid && hasRank) { hi = i; break; }
      }
      if (hi < 0) return;

      var head = (rows[hi] || []).map(function (c) { return String(c == null ? '' : c).replace(/\s+/g, ''); });
      function col(re) { for (var c = 0; c < head.length; c++) { if (re.test(head[c])) return c; } return -1; }
      var cBid = col(/投标人名称|供应商名称/);
      var cRank = col(/^排名$|^名次$/);
      var cSeq = col(/^序号$/);
      var cPrice = col(/报价|投标价格|价格/);
      if (cBid < 0 || (cRank < 0 && cSeq < 0)) return;
      var priceUnit = cPrice >= 0 ? P.headerUnit(head[cPrice]) : '';

      // 信息块：任意位置的「标签 | 值」对
      var section = '', pkgName = '', base = NaN, validCount = NaN;
      for (var k = 0; k < hi; k++) {
        var row = rows[k] || [];
        for (var c = 0; c < row.length; c++) {
          var lab = String(row[c] == null ? '' : row[c]).replace(/\s+/g, '');
          var val = row[c + 1];
          if (/^分标名称$/.test(lab)) section = String(val == null ? '' : val).trim();
          else if (/^分包名称$/.test(lab)) pkgName = String(val == null ? '' : val).trim();
          else if (/^基准价/.test(lab)) base = P.parsePrice(val, { unit: priceUnit });
          else if (/^有效投标人数$/.test(lab)) validCount = E.num(String(val == null ? '' : val));
        }
      }
      if (!section) {
        var parts = String(sh.name || '').split('-');
        section = parts.length >= 2 ? parts.slice(0, 2).join('-') : String(sh.name || '');
        if (parts.length >= 2) pkgName = pkgName || parts[parts.length - 1];
      }
      if (!section) return;

      var prows = [];
      for (var r = hi + 1; r < rows.length; r++) {
        var line = rows[r] || [];
        var bidder = String(line[cBid] == null ? '' : line[cBid]).trim();
        if (!bidder) continue;
        var rankCell = cRank >= 0 ? line[cRank] : line[cSeq];
        var rank = String(rankCell == null ? '' : rankCell).replace(/[^\d]/g, '');
        var price = cPrice >= 0 ? P.parsePrice(line[cPrice], { unit: priceUnit }) : NaN;
        prows.push({ bidder: bidder, rank: rank ? Number(rank) : null, price: price, valid: !!rank });
      }
      if (!prows.length) return;
      out.push({
        section: section,
        packageName: pkgName || sh.name,
        base: isFinite(base) ? base : null,
        validCount: isFinite(validCount) ? validCount : null,
        rows: prows
      });
    });
    return out;
  }

  /* ------------------------- 文件读取 ------------------------- */
  function readWinFile(file) {
    var name = String(file.name || '').toLowerCase();
    if (/\.pdf$/.test(name)) {
      return file.arrayBuffer().then(function (buf) {
        return PdfTable.readAll(buf).then(function (res) { return { rows: res.rows, lines: res.lines, records: res.records }; });
      });
    }
    if (/\.(xlsx|xls)$/.test(name)) {
      return file.arrayBuffer().then(function (buf) {
        var input = new Uint8Array(buf);
        var read = /\.xls$/.test(name) ? X.readXlsWorkbook(input) : X.readWorkbook(input);
        return read.then(function (wb) {
          var rows = [];
          (wb.sheets || []).forEach(function (s) { rows = rows.concat(s.rows || []); });
          return { rows: rows };
        });
      });
    }
    if (/\.(csv|txt)$/.test(name)) {
      return file.arrayBuffer().then(function (buf) { return { rows: X.parseDelimited(X.decodeBytesText(new Uint8Array(buf))) }; });
    }
    if (/\.(mhtml|mht|html?)$/.test(name)) {
      return file.arrayBuffer().then(function (buf) { return { rows: X.readTableFile(new Uint8Array(buf), name) }; });
    }
    return Promise.reject(new Error('仅支持 .pdf / .xlsx / .xls / .csv / .mhtml'));
  }

  /* ------------------------- 导入 ------------------------- */
  function handleWinFile(file) {
    if (!file) return;
    $('winStatus').textContent = '正在解析 ' + file.name + ' …';
    readWinFile(file).then(function (res) {
      var list = (res.records && res.records.length) ? res.records : parseWinRows(res.rows || []);
      if (!list.length) throw new Error('没识别到中标行，请确认表格含「分标名称 / 包号 / 中标厂家 / 投标报价」');
      state.win = list;
      state.meta = parseProjectInfo(res.lines || [], file.name);
      renderMeta();
      $('winStatus').textContent = '已导入 ' + list.length + ' 个包的中标结果 · ' + file.name;
      refreshReady();
      toast('已解析 ' + list.length + ' 条中标结果');
    }).catch(function (err) {
      $('winStatus').textContent = '解析失败：' + err.message;
      toast('解析失败：' + err.message);
    });
  }

  function handleAnaFiles(files) {
    var list = Array.prototype.slice.call(files || []);
    if (!list.length) return;
    $('anaStatus').textContent = '正在解析 ' + list.length + ' 个文件 …';
    var chain = Promise.resolve();
    var added = 0;
    list.forEach(function (file) {
      chain = chain.then(function () {
        return file.arrayBuffer().then(function (buf) {
          var input = new Uint8Array(buf);
          return /\.xls$/i.test(file.name || '') ? X.readXlsWorkbook(input) : X.readWorkbook(input);
        }).then(function (wb) {
          var pkgs = parseAnalysisSheets(wb.sheets || []);
          if (!pkgs.length) return;
          var prefix = String(file.name || '').replace(/\.(xlsx|xls)$/i, '').split('_')[0];
          pkgs.forEach(function (p) {
            p.category = prefix || categoryOf(p.section);
            p.source = file.name;
            state.analysis.push(p);
          });
          state.files.push({ name: file.name, count: pkgs.length });
          added += pkgs.length;
        });
      });
    });
    chain.then(function () {
      renderAnaList();
      $('anaStatus').textContent = added
        ? '已导入 ' + added + ' 个分包 · ' + state.files.length + ' 个文件'
        : '这些文件里没有找到分包明细（需要「单标段计算 / 多标段计算」导出的 Excel）';
      refreshReady();
      toast(added ? '已导入 ' + added + ' 个分包' : '未识别到分包');
    }).catch(function (err) {
      $('anaStatus').textContent = '解析失败：' + err.message;
      toast('解析失败：' + err.message);
    });
  }


  function renderAnaList() {
    $('anaList').innerHTML = state.files.map(function (f, i) {
      return '<span class="m-chip">' + esc(f.name) + '（' + f.count + ' 包）<button type="button" data-i="' + i + '" title="移除">×</button></span>';
    }).join('');
  }

  function refreshReady() {
    var ok = state.win.length > 0 && state.analysis.length > 0;
    $('runBtn').disabled = !ok;
    if (ok) $('runHint').textContent = '已就绪：' + state.win.length + ' 个中标包 · ' + state.analysis.length + ' 个分析分包';
    else if (!state.win.length) $('runHint').textContent = '请先导入中标结果';
    else $('runHint').textContent = '请先导入开标分析表';
  }

  /* ------------------------- 比对 ------------------------- */
  function run() {
    if (!state.win.length || !state.analysis.length) { toast('请先导入两个文件'); return; }
    // 同一包可能导入多行中标候选人（排序 1/2/3），取排名最靠前的一条作为实际中标
    var winBuckets = {};
    state.win.forEach(function (w) {
      var k = norm(w.section) + '|' + pkgKey(w.pkg);
      (winBuckets[k] = winBuckets[k] || []).push(w);
    });
    var winMap = {};
    Object.keys(winBuckets).forEach(function (k) {
      var list = winBuckets[k];
      var best = list[0];
      var bestRank = P.rankNumber(best.rank);
      for (var i = 1; i < list.length; i++) {
        var rk = P.rankNumber(list[i].rank);
        if (rk && (!bestRank || rk < bestRank)) {
          best = list[i];
          bestRank = rk;
        }
      }
      winMap[k] = best;
    });

    var pkgRows = [], watchRows = [];
    state.analysis.forEach(function (p) {
      var w = winMap[norm(p.section) + '|' + pkgKey(p.packageName)];
      var winner = null, winnerRank = null, winnerPrice = null, calcFirst = null, calcFirstRank = null;
      if (w) {
        winner = w.bidder;
        winnerPrice = w.price;
        p.rows.forEach(function (r) {
          if (norm(r.bidder) === norm(w.bidder)) winnerRank = r.rank;
        });
      }
      p.rows.forEach(function (r) {
        if (r.rank === 1 && !calcFirst) { calcFirst = r.bidder; calcFirstRank = 1; }
      });
      var base = p.base;
      var winDev = (winnerPrice != null && base) ? (winnerPrice - base) / base : null;

      pkgRows.push({
        category: p.category,
        section: p.section,
        pkg: p.packageName,
        base: base,
        winner: winner || '—',
        winnerPrice: winnerPrice,
        winnerRank: winnerRank,
        calcFirst: calcFirst || '',
        winDev: winDev,
        watched: winner ? matchesWatch(winner) : false,
        hasWatch: p.rows.some(function (r) { return matchesWatch(r.bidder); }),
        hasWinner: !!winner
      });

      p.rows.forEach(function (r) {
        if (!matchesWatch(r.bidder)) return;
        watchRows.push({
          category: p.category,
          section: p.section,
          pkg: p.packageName,
          base: base,
          bidder: r.bidder,
          price: r.price,
          rank: r.rank,
          dev: (r.price != null && base) ? (r.price - base) / base : null,
          winner: winner || '—',
          winnerPrice: winnerPrice,
          winnerRank: winnerRank,
          winDev: winDev,
          isWinner: !!winner && norm(winner) === norm(r.bidder),
          rankGap: (r.rank != null && winnerRank != null) ? (r.rank - winnerRank) : null
        });
      });
    });

    // 开标明细（含中标比对）：只保留有关注厂家参与、且匹配到中标结果的包
    var detailRows = [];
    state.analysis.forEach(function (p) {
      var w = winMap[norm(p.section) + '|' + pkgKey(p.packageName)];
      if (!w) return;
      var anyWatch = p.rows.some(function (r) { return matchesWatch(r.bidder); });
      if (!anyWatch) return;
      var winnerRank = null;
      p.rows.forEach(function (r) { if (norm(r.bidder) === norm(w.bidder)) winnerRank = r.rank; });
      p.rows.forEach(function (r) {
        detailRows.push({
          category: p.category, section: p.section, pkg: p.packageName, base: p.base,
          bidder: r.bidder, price: r.price, rank: r.rank,
          dev: (r.price != null && p.base) ? (r.price - p.base) / p.base : null,
          winner: w.bidder, winnerPrice: w.price, winnerRank: winnerRank,
          isWinner: norm(w.bidder) === norm(r.bidder)
        });
      });
    });

    pkgRows.sort(compareRows);
    watchRows.sort(compareRows);
    detailRows.sort(function (a, b) {
      return cmpText(a.category, b.category) || cmpText(a.section, b.section) || cmpPkg(a.pkg, b.pkg) ||
        (a.rank == null ? 9999 : a.rank) - (b.rank == null ? 9999 : b.rank);
    });

    state.result = { pkgRows: pkgRows, watchRows: watchRows, detailRows: detailRows };
    renderResult();
    $('resultCard').hidden = false;
    $('exportBtn').disabled = false;
    $('runHint').textContent = '已比对 ' + pkgRows.length + ' 个分包，关注厂家参与 ' + watchRows.length + ' 个';
    $('resultCard').scrollIntoView({ block: 'start' });
  }

  /* ------------------------- 排序 ------------------------- */
  function cmpText(a, b) { return String(a == null ? '' : a).localeCompare(String(b == null ? '' : b), 'zh-CN', { numeric: true }); }
  function cmpPkg(a, b) {
    var ma = String(a == null ? '' : a).match(/(\d+)/);
    var mb = String(b == null ? '' : b).match(/(\d+)/);
    if (ma && mb && Number(ma[1]) !== Number(mb[1])) return Number(ma[1]) - Number(mb[1]);
    return cmpText(a, b);
  }
  function compareRows(a, b) {
    return cmpText(a.category, b.category) || cmpText(a.section, b.section) || cmpPkg(a.pkg, b.pkg) ||
      cmpText(a.bidder, b.bidder);
  }

  /* ------------------------- 渲染 ------------------------- */
  function renderMeta() {
    var box = $('winMeta');
    var m = state.meta || {};
    if (!m.project && !m.code) { box.hidden = true; return; }
    box.hidden = false;
    box.innerHTML = '<span class="w-meta-item">项目名称：<b>' + esc(m.project || '—') + '</b></span>' +
      '<span class="w-meta-item">招标编号：<b>' + esc(m.code || '—') + '</b></span>';
  }

  function renderResult() {
    var r = state.result;
    var joined = r.pkgRows.filter(function (x) { return x.hasWinner; });
    var watchedPkgs = {};
    r.watchRows.forEach(function (w) { watchedPkgs[w.category + '|' + w.section + '|' + w.pkg] = 1; });
    var watchedWins = r.watchRows.filter(function (w) { return w.isWinner; }).length;
    var devs = joined.filter(function (x) { return x.winDev != null; });
    var avgDev = devs.length ? devs.reduce(function (a, x) { return a + x.winDev; }, 0) / devs.length : null;

    $('resultSub').textContent = '分析分包 ' + r.pkgRows.length + ' 个 · 匹配到中标结果 ' + joined.length +
      ' 个 · 关注厂家参与 ' + Object.keys(watchedPkgs).length + ' 个包';
    $('winMetrics').innerHTML = [
      ['分析分包', r.pkgRows.length],
      ['匹配中标结果', joined.length],
      ['关注厂家参与', Object.keys(watchedPkgs).length],
      ['关注厂家中标', watchedWins],
      ['中标价与基准价平均偏差', avgDev == null ? '—' : pct(avgDev)]
    ].map(function (m) {
      return '<div class="m-metric"><span>' + m[0] + '</span><b>' + m[1] + '</b></div>';
    }).join('');

    // 一、按物资类别分组的「关注厂家 vs 中标厂家」比对
    var byCat = {};
    r.watchRows.forEach(function (w) {
      (byCat[w.category] = byCat[w.category] || []).push(w);
    });
    var cats = Object.keys(byCat).sort(function (a, b) { return a.localeCompare(b, 'zh-CN'); });

    $('watchGroups').innerHTML = cats.length ? cats.map(function (cat) {
      var list = byCat[cat];
      var body = list.map(function (w, i) {
        var cls = [];
        if (w.isWinner) cls.push('hl');
        return '<tr' + (cls.length ? ' class="' + cls.join(' ') + '"' : '') + '>' +
          '<td class="num">' + (i + 1) + '</td>' +
          '<td>' + esc(w.bidder) + '</td>' +
          '<td>' + esc(w.section) + '</td>' +
          '<td class="num">' + esc(w.pkg) + '</td>' +
          '<td class="num">' + fmt6(w.price) + '</td>' +
          '<td class="num">' + (w.rank == null ? '—' : w.rank) + '</td>' +
          '<td>' + esc(w.winner) + '</td>' +
          '<td class="num">' + (w.winnerRank == null ? '—' : w.winnerRank) + '</td>' +
          '<td class="num">' + fmt6(w.base) + '</td>' +
          '<td class="num">' + pct(w.dev) + '</td>' +
          '<td class="num">' + pct(w.winDev) + '</td>' +
          '<td class="num">' + (w.rankGap == null ? '—' : w.rankGap) + '</td>' +
          '<td class="num">' + (w.isWinner ? '<span class="b-tag ok">中标</span>' : '<span class="b-tag muted">未中</span>') + '</td>' +
          '</tr>';
      }).join('');
      return '<h4 class="w-cat">' + esc(cat) + '（' + list.length + ' 条）</h4>' +
        '<div class="b-tablewrap"><table class="b-result-table">' +
        '<thead><tr>' +
        '<th class="num" style="width:46px">序号</th><th>关注厂家</th><th style="width:150px">分标名称</th>' +
        '<th class="num" style="width:64px">包号</th><th class="num" style="width:120px">投标价(万元)</th>' +
        '<th class="num" style="width:64px">排名</th><th>中标厂家</th><th class="num" style="width:80px">中标排名</th>' +
        '<th class="num" style="width:120px">基准价(万元)</th><th class="num" style="width:86px">我方偏差</th>' +
        '<th class="num" style="width:86px">中标偏差</th><th class="num" style="width:70px">排名差</th>' +
        '<th class="num" style="width:70px">结果</th>' +
        '</tr></thead><tbody>' + body + '</tbody></table></div>';
    }).join('') : '<div class="w-empty">没有关注厂家参与这些分包（可在上面输入厂家名添加）</div>';

    // 二、每包中标比对（关注列表非空时只看关注厂家参与过的包）
    var pkgList = state.watch.length ? r.pkgRows.filter(function (x) { return x.hasWatch; }) : r.pkgRows;
    $('pkgBody').innerHTML = pkgList.map(function (x, i) {
      var cls = x.watched ? ' class="hl"' : '';
      return '<tr' + cls + '>' +
        '<td class="num">' + (i + 1) + '</td>' +
        '<td>' + esc(x.category) + '</td>' +
        '<td>' + esc(x.section) + '</td>' +
        '<td class="num">' + esc(x.pkg) + '</td>' +
        '<td>' + esc(x.winner) + '</td>' +
        '<td class="num">' + fmt6(x.winnerPrice) + '</td>' +
        '<td class="num">' + fmt6(x.base) + '</td>' +
        '<td class="num">' + pct(x.winDev) + '</td>' +
        '<td class="num">' + (x.winnerRank == null ? '—' : x.winnerRank) + '</td>' +
        '<td>' + esc(x.calcFirst || '—') + '</td>' +
        '<td class="num">' + (x.watched ? '<span class="b-tag ok">是</span>' : '') + '</td>' +
        '</tr>';
    }).join('');
  }

  function init() {
    state.watch = readWatch();
    renderChips();

    $('winPick').addEventListener('click', function () { $('winFile').click(); });
    $('winFile').addEventListener('change', function () { handleWinFile(this.files[0]); this.value = ''; });
    $('anaPick').addEventListener('click', function () { $('anaFile').click(); });
    $('anaFile').addEventListener('change', function () { handleAnaFiles(this.files); this.value = ''; });
    $('runBtn').addEventListener('click', run);
    $('addWatch').addEventListener('click', addWatch);
    $('watchInput').addEventListener('keydown', function (e) { if (e.key === 'Enter') addWatch(); });
    $('watchChips').addEventListener('click', function (e) {
      var b = e.target.closest('button[data-i]');
      if (!b) return;
      state.watch.splice(Number(b.getAttribute('data-i')), 1);
      saveWatch();
      renderChips();
    });
    $('winClear').addEventListener('click', function () {
      state.win = []; $('winStatus').textContent = '尚未导入中标结果'; $('winMeta').hidden = true;
      refreshReady();
    });
    $('anaList').addEventListener('click', function (e) {
      var b = e.target.closest('button[data-i]');
      if (!b) return;
      var idx = Number(b.getAttribute('data-i'));
      var f = state.files[idx];
      if (!f) return;
      state.analysis = state.analysis.filter(function (p) { return p.source !== f.name; });
      state.files.splice(idx, 1);
      renderAnaList();
      refreshReady();
    });
    $('anaClear').addEventListener('click', function () {
      state.analysis = []; state.files = []; $('anaStatus').textContent = '尚未导入开标分析表';
      renderAnaList(); refreshReady();
    });
    $('exportBtn').addEventListener('click', exportExcel);
  }

  function renderChips() {
    $('watchChips').innerHTML = state.watch.map(function (t, i) {
      return '<span class="m-chip">' + esc(t) + '<button type="button" data-i="' + i + '" title="移除">×</button></span>';
    }).join('');
  }
  function addWatch() {
    var v = String($('watchInput').value || '').trim();
    if (!v) return;
    if (state.watch.indexOf(v) < 0) state.watch.push(v);
    saveWatch();
    $('watchInput').value = '';
    renderChips();
  }

  function exportExcel() {
    var r = state.result;
    if (!r) { toast('还没有比对结果'); return; }
    var info = [
      ['项目名称', state.meta.project || ''],
      ['招标编号', state.meta.code || ''],
      [],
      ['序号', '物资类别', '分标名称', '包号', '关注厂家', '关注厂家报价(万元)', '关注厂家排名', '中标厂家',
        '中标价(万元)', '中标排名', '基准价(万元)', '关注厂家偏差率(%)', '中标偏差率(%)', '排名差', '是否中标']
    ];
    r.watchRows.forEach(function (w, i) {
      info.push([i + 1, w.category, w.section, w.pkg, w.bidder, E.round(w.price, 6), w.rank == null ? '' : w.rank,
        w.winner, w.winnerPrice == null ? '' : E.round(w.winnerPrice, 6), w.winnerRank == null ? '' : w.winnerRank,
        w.base == null ? '' : E.round(w.base, 6), w.dev == null ? '' : E.round(w.dev * 100, 2),
        w.winDev == null ? '' : E.round(w.winDev * 100, 2), w.rankGap == null ? '' : w.rankGap, w.isWinner ? '是' : '']);
    });

    var pkgSheet = [['序号', '物资类别', '分标名称', '包号', '中标厂家', '中标价(万元)', '基准价(万元)', '偏差率(%)', '中标排名', '计算第一名', '关注厂家中标']];
    (state.watch.length ? r.pkgRows.filter(function (x) { return x.hasWatch; }) : r.pkgRows).forEach(function (x, i) {
      pkgSheet.push([i + 1, x.category, x.section, x.pkg, x.winner, x.winnerPrice == null ? '' : E.round(x.winnerPrice, 6),
        x.base == null ? '' : E.round(x.base, 6), x.winDev == null ? '' : E.round(x.winDev * 100, 2),
        x.winnerRank == null ? '' : x.winnerRank, x.calcFirst, x.watched ? '是' : '']);
    });

    // 三、开标明细 + 中标比对（相当于在开标分析表上加了中标厂家列）
    var detailSheet = [['物资类别', '分标名称', '包号', '基准价(万元)', '投标人名称', '投标报价(万元)', '偏差率(%)',
      '排名', '中标厂家', '中标价(万元)', '中标排名', '是否中标']];
    (r.detailRows || []).forEach(function (d) {
      detailSheet.push([d.category, d.section, d.pkg, d.base == null ? '' : E.round(d.base, 6), d.bidder,
        d.price == null ? '' : E.round(d.price, 6), d.dev == null ? '' : E.round(d.dev * 100, 2),
        d.rank == null ? '' : d.rank, d.winner, d.winnerPrice == null ? '' : E.round(d.winnerPrice, 6),
        d.winnerRank == null ? '' : d.winnerRank, d.isWinner ? '是' : '']);
    });

    var bytes = X.writeWorkbook([
      { name: '关注厂家比对', rows: info, headerRow: 3, centerCols: [0, 3, 6, 9, 13, 14], rowHeight: 20 },
      { name: '每包中标比对', rows: pkgSheet, headerRow: 0, centerCols: [0, 3, 8, 10], rowHeight: 20 },
      { name: '开标明细(含中标)', rows: detailSheet, headerRow: 0, centerCols: [0, 2, 7, 10, 11], rowHeight: 20 }
    ]);
    var blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    var d = new Date();
    var stamp = d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0') +
      '_' + String(d.getHours()).padStart(2, '0') + String(d.getMinutes()).padStart(2, '0');
    var safe = function (s) { return String(s || '').replace(/[\\\/:*?"<>|]/g, '_').replace(/\s+/g, '').slice(0, 50); };
    a.href = url;
    a.download = [safe(state.meta.code), safe(state.meta.project), '关注厂家比对'].filter(Boolean).join('_') + '_' + stamp + '.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    toast('已导出比对表');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
