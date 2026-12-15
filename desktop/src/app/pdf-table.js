(function (global) {
  'use strict';

  /* ------------------------- PDF 表格还原 -------------------------
     支持多种中标候选人公示模板：
       · 有/无「分标编号」列
       · 有/无「排序」列
       · 「分标名称」跨两行、「推荐中标候选人」跨两行
       · 续页没有表头（沿用上一页的列位置）
     输出：records = [{ code, section, pkg, bidder, price, rank }]
  ---------------------------------------------------------------- */

  var HEAD_KEY = /分标名称|标段名称|包号|分包|中标候选|中标人|中标单位|投标报价|投标价格|报价|排序|名次|质量|交货期|资格能力|评标情况/;
  var NUM_RE = /^[\d,]+(\.\d+)?$/;

  function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ''); }
  function toNum(s) {
    var v = Number(String(s == null ? '' : s).replace(/[,，\s]/g, ''));
    return isFinite(v) ? v : NaN;
  }

  function groupLines(its) {
    var lines = [];
    its.forEach(function (it) {
      var hit = null;
      for (var i = 0; i < lines.length; i++) { if (Math.abs(lines[i].y - it.y) <= 4) { hit = lines[i]; break; } }
      if (!hit) { hit = { y: it.y, items: [] }; lines.push(hit); }
      hit.items.push(it);
    });
    lines.forEach(function (l) { l.items.sort(function (a, b) { return a.x - b.x; }); });
    lines.sort(function (a, b) { return b.y - a.y; });
    return lines;
  }

  /** 从页面文字里找表头（单元格可能跨行，用 y 窗口扫描），返回列模板 */
  function detectHeader(items) {
    var its = items.slice().sort(function (a, b) { return b.y - a.y; });
    var best = null;
    for (var i = 0; i < its.length; i++) {
      var win = its.filter(function (o) { return Math.abs(o.y - its[i].y) <= 10; });
      var text = win.slice().sort(function (a, b) { return a.x - b.x; }).map(function (o) { return o.s; }).join('');
      var hits = (text.match(/分标名称|标段名称|包号|分包|中标候选|投标报价|投标价格|报价|排序|质量|交货期|资格能力|评标情况/g) || []).length;
      var hasKey = /分标名称|标段名称|包号|中标候选/.test(text);
      if (!hasKey || hits < 3) continue;
      if (!best || hits > best.hits) best = { items: win, hits: hits, y: its[i].y };
    }
    if (!best) return null;

    var band = items.filter(function (o) { return Math.abs(o.y - best.y) <= 20; });
    var sorted = band.slice().sort(function (a, b) { return a.x - b.x; });
    var cols = [];
    sorted.forEach(function (it) {
      var last = cols[cols.length - 1];
      if (last && it.x - last.x <= 22) { last.text += it.s; }
      else cols.push({ x: it.x, text: it.s });
    });
    if (cols.length < 4) return null;

    var roles = { section: -1, pkg: -1, bidder: -1, price: -1, rank: -1, code: -1 };
    cols.forEach(function (c, idx) {
      var t = clean(c.text);
      if (roles.section < 0 && /分标名称|标段名称/.test(t)) roles.section = idx;
      else if (roles.code < 0 && /编号/.test(t)) roles.code = idx;
      else if (roles.pkg < 0 && /包号|分包|标包/.test(t)) roles.pkg = idx;
      else if (roles.bidder < 0 && /中标候选|中标人|中标单位/.test(t)) roles.bidder = idx;
      else if (roles.price < 0 && /投标报价|投标价格|报价/.test(t)) roles.price = idx;
      else if (roles.rank < 0 && /排序|名次|排名/.test(t)) roles.rank = idx;
    });
    if (roles.bidder < 0 || roles.price < 0) return null;
    return { y: best.y, cols: cols, roles: roles };
  }
  function colOf(tpl, x) {
    var best = -1, bd = 1e9;
    for (var c = 0; c < tpl.cols.length; c++) {
      var d = Math.abs(x - tpl.cols[c].x);
      if (d < bd) { bd = d; best = c; }
    }
    return best;
  }

  function scanPage(items, template) {
    var its = items.filter(function (i) { return i.str && i.str.trim(); })
      .map(function (i) { return { x: i.transform[4], y: i.transform[5], s: i.str.trim() }; });
    if (!its.length) return { template: template, records: [] };

    var head = detectHeader(its);
    var tpl = head || template;
    if (!tpl) return { template: null, records: [] };

    var body = head ? its.filter(function (i) { return i.y < head.y - 18; }) : its.slice();
    if (body.length < 4) return { template: tpl, records: [] };

    // 每个项目归到最近的列
    var bucketsByCol = tpl.cols.map(function () { return []; });
    body.forEach(function (i) {
      var c = colOf(tpl, i.x);
      // 单独的连接符「-」归到分标名称列
      if (tpl.roles.section >= 0 && /^[-—–]$/.test(i.s)) {
        c = tpl.roles.section;
      }
      if (c >= 0) bucketsByCol[c].push(i);
    });

    // 价格列：优先用表头识别出的列，否则取数字最多的列
    var priceCol = -1;
    if (tpl.roles.price >= 0) {
      var n = bucketsByCol[tpl.roles.price].filter(function (i) { return NUM_RE.test(i.s); }).length;
      if (n >= 2) priceCol = tpl.roles.price;
    }
    if (priceCol < 0) {
      var bestN = 0;
      bucketsByCol.forEach(function (arr, idx) {
        var n2 = arr.filter(function (i) { return NUM_RE.test(i.s); }).length;
        if (n2 > bestN) { bestN = n2; priceCol = idx; }
      });
    }
    if (priceCol < 0 || !bucketsByCol[priceCol]) return { template: tpl, records: [] };

    var centers = bucketsByCol[priceCol]
      .filter(function (i) { return NUM_RE.test(i.s); })
      .map(function (i) { return i.y; })
      .sort(function (a, b) { return b - a; });
    var merged = [];
    var group = [];
    function flushGroup() {
      if (!group.length) return;
      var sum = 0;
      group.forEach(function (v) { sum += v; });
      merged.push(sum / group.length);
      group = [];
    }
    centers.forEach(function (y) {
      if (!group.length || Math.abs(group[group.length - 1] - y) <= 18) { group.push(y); return; }
      flushGroup();
      group.push(y);
    });
    flushGroup();
    if (!merged.length) return { template: tpl, records: [] };

    var rows = merged.map(function (y) { return { y: y, cells: tpl.cols.map(function () { return []; }) }; });
    body.forEach(function (i) {
      var c = colOf(tpl, i.x);
      if (tpl.roles.section >= 0 && /^[-—–]$/.test(i.s)) c = tpl.roles.section;
      if (c < 0) return;
      var bi = -1, bd = 1e9;
      for (var k = 0; k < rows.length; k++) {
        var d = Math.abs(rows[k].y - i.y);
        if (d < bd) { bd = d; bi = k; }
      }
      if (bi < 0 || bd > 26) return;
      rows[bi].cells[c].push(i);
    });

    var records = [];
    rows.forEach(function (b) {
      function cell(role) {
        var idx = tpl.roles[role];
        if (idx == null || idx < 0) return '';
        var arr = b.cells[idx] || [];
        return arr.sort(function (a, c) { return (c.y - a.y) || (a.x - c.x); })
          .map(function (o) { return o.s; }).join('').trim();
      }
      var bidder = cell('bidder');
      var price = toNum(cell('price'));
      var section = cell('section');
      var pkg = cell('pkg');
      if (pkg.indexOf('-') === 0) { section += '-'; pkg = pkg.replace(/^-\s*/, ''); }
      if (!bidder || !isFinite(price) || price <= 0) return;
      if (!section) return;
      records.push({
        code: cell('code'),
        section: section.replace(/-\s+/g, '-'),
        pkg: pkg.replace(/\s+/g, ''),
        bidder: bidder,
        price: price,
        rank: normRank(cell('rank'))
      });
    });
    return { template: tpl, records: records };
  }
  /** 「第一/第二/第三」或「1/2/3」统一成数字字符串 */
  function normRank(text) {
    var t = String(text == null ? '' : text);
    var m = t.match(/第\s*([一二三四五六七八九十])\s*名?/);
    if (m) {
      var map = { '一': '1', '二': '2', '三': '3', '四': '4', '五': '5', '六': '6', '七': '7', '八': '8', '九': '9', '十': '10' };
      return map[m[1]] || '';
    }
    var d = t.replace(/[^\d]/g, '');
    return d;
  }

  function pageLines(items) {
    var its = items.filter(function (i) { return i.str && i.str.trim(); })
      .map(function (i) { return { x: i.transform[4], y: i.transform[5], s: i.str }; });
    var lines = groupLines(its);
    return lines.map(function (l) {
      return l.items.map(function (o) { return o.s; }).join('').replace(/\s+/g, ' ').trim();
    }).filter(function (s) { return !!s; });
  }

  /** 一次解析：返回 { records, rows, lines } */
  function readAll(buf) {
    if (!global.pdfjsLib) return Promise.reject(new Error('PDF 组件未加载'));
    var task = global.pdfjsLib.getDocument({ data: new Uint8Array(buf) });
    return task.promise.then(function (doc) {
      var records = [], lines = [];
      var tpl = null;
      var chain = Promise.resolve();
      var nums = [];
      for (var i = 1; i <= doc.numPages; i++) nums.push(i);
      nums.forEach(function (p) {
        chain = chain.then(function () {
          return doc.getPage(p).then(function (page) {
            return page.getTextContent().then(function (tc) {
              var res = scanPage(tc.items, tpl);
              tpl = res.template || tpl;
              res.records.forEach(function (r) { records.push(r); });
              pageLines(tc.items).forEach(function (s) { lines.push(s); });
            });
          });
        });
      });
      return chain.then(function () {
        var seen = {}, uniq = [];
        records.forEach(function (r) {
          var k = r.section + '|' + r.pkg + '|' + r.bidder;
          if (seen[k] != null) {
            var prev = uniq[seen[k]];
            if (String(r.price).length > String(prev.price).length) uniq[seen[k]] = r;
            return;
          }
          seen[k] = uniq.length; uniq.push(r);
        });
        records = uniq;
        return {
          records: records,
          rows: records.map(function (r) { return [r.code, r.section, r.pkg, r.bidder, r.price, r.rank]; }),
          lines: lines
        };
      });
    });
  }

  function readPdfTables(buf) { return readAll(buf).then(function (res) { return res.rows; }); }
  function readPdfLines(buf) { return readAll(buf).then(function (res) { return res.lines; }); }

  global.PdfTable = { read: readPdfTables, lines: readPdfLines, readAll: readAll, records: readAll,
    _debug: { detectHeader: detectHeader, scanPage: scanPage } };
})(window);
