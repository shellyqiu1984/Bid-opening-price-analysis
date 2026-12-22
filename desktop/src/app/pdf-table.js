(function (global) {
  'use strict';

  /* ------------------------- PDF 表格 / 文本还原 -------------------------
     支持多种中标候选人公示模板：
       · 有/无「分标编号」列
       · 有/无「排序」列
       · 「分标名称」跨两行、「推荐中标候选人」跨两行、表头竖排折行（投标报/价（万/元）
       · 续页没有表头（沿用上一页的列位置）
       · 表格行被分页截断：同一行的前/后几行文字在相邻两页，自动拼回
     输出：records = [{ code, section, pkg, bidder, price, rank }]
  ---------------------------------------------------------------- */

  var NUM_RE = /^[\d,]+(\.\d+)?$/;

  function clean(s) { return String(s == null ? '' : s).replace(/\s+/g, ''); }
  function toNum(s) {
    var v = Number(String(s == null ? '' : s).replace(/[,，\s]/g, ''));
    return isFinite(v) ? v : NaN;
  }
  /** 「第一/第二/第三」或「1/2/3」统一成数字字符串 */
  function normRank(text) {
    var t = String(text == null ? '' : text);
    var m = t.match(/第\s*([一二三四五六七八九十])\s*名?/);
    if (m) {
      var map = { '一': '1', '二': '2', '三': '3', '四': '4', '五': '5', '六': '6', '七': '7', '八': '8', '九': '9', '十': '10' };
      return map[m[1]] || '';
    }
    return t.replace(/[^\d]/g, '');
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

  /** 同一行里紧挨着的文字片段合并成一个 run（如 "-10kV-" + "安"） */
  function mergeRuns(its, pg) {
    var lines = groupLines(its);
    var out = [];
    lines.forEach(function (line) {
      var cur = null;
      line.items.forEach(function (it) {
        if (cur && it.x - (cur.x + cur.w) <= 1.5) {
          cur.s += it.s;
          cur.w = (it.x + it.w) - cur.x;
        } else {
          cur = { x: it.x, y: it.y, s: it.s, w: it.w, pg: pg };
          out.push(cur);
        }
      });
    });
    return out;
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

    // 表头按行聚合：只并入表头碎片行（短文字、不含句读、不是数据），避免把正文句子当列
    function isHeaderLine(arr) {
      if (!arr.length) return false;
      return arr.every(function (o) {
        var s = String(o.s).replace(/\s+/g, '');
        if (!s || s.length > 14) return false;
        if (/[，。；：、！？,;:!?]/.test(s)) return false;
        if (/^\d+$/.test(s)) return false;
        if (/^包\d+$/.test(s)) return false;
        return true;
      });
    }
    var lines = [];
    items.forEach(function (o) {
      var hit = null;
      for (var li = 0; li < lines.length; li++) { if (Math.abs(lines[li].y - o.y) <= 4) { hit = lines[li]; break; } }
      if (!hit) { hit = { y: o.y, items: [] }; lines.push(hit); }
      hit.items.push(o);
    });
    lines.sort(function (a, b) { return b.y - a.y; });
    var anchorLine = null;
    for (var li2 = 0; li2 < lines.length; li2++) {
      if (Math.abs(lines[li2].y - best.y) <= 10) { anchorLine = lines[li2]; break; }
    }
    var band = anchorLine ? anchorLine.items.slice() : items.filter(function (o) { return Math.abs(o.y - best.y) <= 20; });
    if (anchorLine) {
      var edge = anchorLine.y;
      for (var d = 0; d < 6; d++) {
        var down = null;
        lines.forEach(function (l) { if (l.y < edge - 2 && edge - l.y <= 16 && (!down || l.y > down.y)) down = l; });
        if (!down || !isHeaderLine(down.items)) break;
        band = band.concat(down.items);
        edge = down.y;
      }
      edge = anchorLine.y;
      for (var u = 0; u < 4; u++) {
        var up = null;
        lines.forEach(function (l) { if (l.y > edge + 2 && l.y - edge <= 16 && (!up || l.y < up.y)) up = l; });
        if (!up || !isHeaderLine(up.items)) break;
        band = band.concat(up.items);
        edge = up.y;
      }
    }
    var sorted = band.slice().sort(function (a, b) { return (a.x - b.x) || (b.y - a.y); });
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
    var bottomY = band.reduce(function (m, o) { return Math.min(m, o.y); }, best.y);
    return { y: best.y, bottomY: bottomY, cols: cols, roles: roles };
  }

  function colOf(tpl, x) {
    var best = -1, bd = 1e9;
    for (var c = 0; c < tpl.cols.length; c++) {
      var d = Math.abs(x - tpl.cols[c].x);
      if (d < bd) { bd = d; best = c; }
    }
    return best;
  }

  function rowText(items) {
    return (items || []).slice()
      .sort(function (a, b) {
        return ((a.pg || 0) - (b.pg || 0)) || (b.y - a.y) || (a.x - b.x);
      })
      .map(function (o) { return o.s; })
      .join('').trim();
  }

  function cellText(cells, roles, role) {
    var idx = roles[role];
    if (idx == null || idx < 0) return '';
    return rowText(cells[idx]);
  }

  function isCompleteRow(cells, roles) {
    return !!(cellText(cells, roles, 'section') && cellText(cells, roles, 'bidder') &&
      isFinite(toNum(cellText(cells, roles, 'price'))));
  }

  function buildRecord(cells, roles) {
    var bidder = cellText(cells, roles, 'bidder');
    var price = toNum(cellText(cells, roles, 'price'));
    var section = cellText(cells, roles, 'section');
    var pkg = cellText(cells, roles, 'pkg');
    if (pkg.indexOf('-') === 0) { section += '-'; pkg = pkg.replace(/^-\s*/, ''); }
    // 包号列很窄，长项目单位/名称可能折进这一列，这里只取「包N」
    var pkgHit = pkg.match(/包\s*\d+/);
    if (pkgHit) pkg = pkgHit[0].replace(/\s+/g, '');
    if (!bidder || bidder.length < 4 || !/公司|厂|集团|中心|研究所|工作室|事业部/.test(bidder)) return null;
    if (!isFinite(price) || price <= 0) return null;
    if (!section) return null;
    return {
      code: cellText(cells, roles, 'code'),
      section: section.replace(/-\s+/g, '-'),
      pkg: pkg.replace(/\s+/g, ''),
      bidder: bidder,
      price: price,
      rank: normRank(cellText(cells, roles, 'rank'))
    };
  }

  function scanPage(items, template, pg) {
    var its = items.filter(function (i) { return i.str && i.str.trim(); })
      .map(function (i) {
        return { x: i.transform[4], y: i.transform[5], s: i.str.trim(), w: isFinite(i.width) ? i.width : 0, pg: pg || 1 };
      });
    var runs = mergeRuns(its, pg || 1);
    if (!runs.length) return { template: template, rows: [] };

    var head = detectHeader(its);
    var tpl = head || template;
    if (!tpl) return { template: null, rows: [] };

    var body = head ? runs.filter(function (i) { return i.y < head.bottomY - 6; }) : runs.slice();
    if (body.length < 2) return { template: tpl, rows: [] };

    // 每个 run 归到最近的列
    var bucketsByCol = tpl.cols.map(function () { return []; });
    body.forEach(function (i) {
      var c = colOf(tpl, i.x);
      // 单独的连接符「-」归到分标名称列
      if (tpl.roles.section >= 0 && /^[-—–]$/.test(i.s) && (tpl.roles.pkg < 0 || i.x < tpl.cols[tpl.roles.pkg].x)) {
        c = tpl.roles.section;
      }
      if (c >= 0) bucketsByCol[c].push(i);
    });

    // 行锚点：有「排序」列且能拿到每行一个数字时用它（行高不一致也稳）；否则用报价列数字
    var anchorYs = [];
    if (tpl.roles.rank >= 0) {
      anchorYs = bucketsByCol[tpl.roles.rank]
        .filter(function (i) { return /^\d+$/.test(i.s); })
        .map(function (i) { return i.y; })
        .sort(function (a, b) { return b - a; });
    }
    var useAnchor = anchorYs.length >= 1;
    var anchors = [];
    if (useAnchor) {
      anchorYs.forEach(function (y) {
        if (!anchors.length || Math.abs(anchors[anchors.length - 1] - y) > 6) anchors.push(y);
      });
    }
    var merged = [];
    if (useAnchor) {
      merged = anchors.slice();
    } else {
      var priceCol = -1, bestN = 0;
      if (tpl.roles.price >= 0) {
        var pn = bucketsByCol[tpl.roles.price].filter(function (i) { return NUM_RE.test(i.s.replace(/\s/g, '')); }).length;
        if (pn >= 2) priceCol = tpl.roles.price;
      }
      if (priceCol < 0) {
        bucketsByCol.forEach(function (arr, idx) {
          var n2 = arr.filter(function (i) { return NUM_RE.test(i.s.replace(/\s/g, '')); }).length;
          if (n2 > bestN) { bestN = n2; priceCol = idx; }
        });
      }
      if (priceCol < 0 || !bucketsByCol[priceCol]) return { template: tpl, rows: [] };
      var centers = bucketsByCol[priceCol]
        .filter(function (i) { return NUM_RE.test(i.s.replace(/\s/g, '')); })
        .map(function (i) { return i.y; })
        .sort(function (a, b) { return b - a; });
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
    }
    if (!merged.length) return { template: tpl, rows: [] };

    // 行间距（锚点法：取相邻间距的中位数，作为行带半宽）
    var bandHalf = 26;
    if (useAnchor && merged.length >= 2) {
      var gaps = [];
      for (var gi = 1; gi < merged.length; gi++) gaps.push(Math.abs(merged[gi - 1] - merged[gi]));
      gaps.sort(function (a, b) { return a - b; });
      bandHalf = gaps[Math.floor(gaps.length / 2)] / 2;
      if (bandHalf < 16) bandHalf = 16;
    }
    var rows = merged.map(function (y) {
      return { y: y, pg: pg || 1, cells: tpl.cols.map(function () { return []; }) };
    });
    var assigned = new Set();
    body.forEach(function (i) {
      var c = colOf(tpl, i.x);
      if (tpl.roles.section >= 0 && /^[-—–]$/.test(i.s)) c = tpl.roles.section;
      if (c < 0) return;
      var bi = -1, bd = 1e9;
      for (var k = 0; k < rows.length; k++) {
        var d = Math.abs(rows[k].y - i.y);
        if (d < bd) { bd = d; bi = k; }
      }
      if (bi < 0 || bd > bandHalf) return;
      rows[bi].cells[c].push(i);
      assigned.add(i);
    });
    var leftovers = [];
    body.forEach(function (i) {
      if (assigned.has(i)) return;
      // 页首（表头下到第一行之间）的碎片：上一页被截断的续行，全部保留；
      // 页尾只保留紧贴最后一行的碎片，正文说明文字丢弃
      if (rows.length && i.y > rows[0].y) { leftovers.push(i); return; }
      var nearest = 1e9;
      for (var q = 0; q < rows.length; q++) nearest = Math.min(nearest, Math.abs(rows[q].y - i.y));
      if (nearest <= bandHalf + 12) leftovers.push(i);
    });
    if (leftovers.length) {
      var cells = tpl.cols.map(function () { return []; });
      leftovers.forEach(function (i) {
        var c = colOf(tpl, i.x);
        if (c >= 0) cells[c].push(i);
      });
      if (rows.length) {
        var firstHas = rows[0].y;
        var top = leftovers.some(function (i) { return i.y > firstHas + 10; });
        var frag = { y: firstHas, pg: pg || 1, cells: cells };
        if (top) { frag._top = true; rows.unshift(frag); }
        else { frag._bottom = true; rows.push(frag); }
      } else {
        rows.push({ y: 0, pg: pg || 1, cells: cells, _top: true, _bottom: true });
      }
    }
    rows.forEach(function (r) { r._complete = isCompleteRow(r.cells, tpl.roles); });
    return { template: tpl, rows: rows };
  }

  function mergeCells(target, src) {
    src.forEach(function (arr, ci) {
      if (arr && arr.length && target[ci]) target[ci] = target[ci].concat(arr);
    });
  }

  /** 分页截断的行：无排序/不完整的碎片行合并到相邻的完整行 */
  function stitchRows(rows, roles) {
    var hasRankCol = roles && roles.rank >= 0;
    var out = rows.slice();
    var changed = true;
    while (changed) {
      changed = false;
      for (var i = 0; i < out.length; i++) {
        var r = out[i];
        if (r._complete && (!hasRankCol || cellText(r.cells, roles, 'rank'))) continue;
        var prev = out[i - 1], next = out[i + 1];
        var preferPrev = !r._bottom || r._top;
        var order = preferPrev ? [[prev, 1], [next, 2]] : [[next, 2], [prev, 1]];
        var done = false;
        for (var oi = 0; oi < order.length; oi++) {
          var nb = order[oi][0];
          if (!nb || !nb._complete) continue;
          mergeCells(nb.cells, r.cells);
          out.splice(i, 1);
          changed = true; done = true; break;
        }
        if (done) break;
      }
    }
    return out;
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
      var allRows = [];
      var roles = null;
      var lines = [];
      var tpl = null;
      var chain = Promise.resolve();
      var nums = [];
      for (var i = 1; i <= doc.numPages; i++) nums.push(i);
      nums.forEach(function (p) {
        chain = chain.then(function () {
          return doc.getPage(p).then(function (page) {
            return page.getTextContent().then(function (tc) {
              var res = scanPage(tc.items, tpl, p);
              tpl = res.template || tpl;
              if (res.template) roles = res.template.roles;
              res.rows.forEach(function (r) { allRows.push(r); });
              pageLines(tc.items).forEach(function (s) { lines.push(s); });
            });
          });
        });
      });
      return chain.then(function () {
        var rows = stitchRows(allRows, roles);
        var records = [];
        rows.forEach(function (row) {
          if (!roles) return;
          var rec = buildRecord(row.cells, roles);
          if (rec) records.push(rec);
        });
        // 去重：同 分标+包+投标人，保留报价更完整（位数更长）的一条
        var seen = {}, uniq = [];
        records.forEach(function (r) {
          var k = r.section + '|' + r.pkg + '|' + r.bidder;
          if (seen[k] != null) {
            var prev = uniq[seen[k]];
            if (String(r.price).length > String(prev.price).length) uniq[seen[k]] = r;
            return;
          }
          seen[k] = uniq.length;
          uniq.push(r);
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

  global.PdfTable = {
    read: readPdfTables, lines: readPdfLines, readAll: readAll, records: readAll,
    _debug: { detectHeader: detectHeader, scanPage: scanPage, stitchRows: stitchRows, buildRecord: buildRecord }
  };
})(window);
