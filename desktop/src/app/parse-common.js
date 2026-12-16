/*
 * 公共解析工具（浏览器 + Node 均可复用）
 * ---------------------------------------------------------------
 * 统一解决各页面重复且逐渐分叉的：
 *   - 报价/折扣率数值解析（元/万元/万、百分比、全角数字、货币符号）
 *   - 表头行定位与列名识别
 *   - 文件签名（重复选择去重）
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ParseCommon = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  function round(n, digits) {
    var f = Math.pow(10, digits == null ? 6 : digits);
    return Math.round(n * f) / f;
  }

  function toHalfWidth(s) {
    return String(s == null ? '' : s)
      .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
      .replace(/[．。]/g, '.')
      .replace(/[－−]/g, '-')
      .replace(/％/g, '%');
  }

  /**
   * 从表头文字判断单位：
   *   'wan' 万元 / 万；'yuan' 元；'pct' 百分比；'' 未说明。
   */
  function headerUnit(text) {
    var s = String(text == null ? '' : text).replace(/\s+/g, '');
    if (!s) return '';
    if (/折扣率|下浮率|费率/.test(s) || /[%％]/.test(s)) return 'pct';
    if (/万/.test(s)) return 'wan';
    if (/元/.test(s)) return 'yuan';
    return '';
  }

  /**
   * 统一数值解析。
   * @param {*} raw 原始单元格值
   * @param {object} [opts]
   * @param {boolean} [opts.isDiscount] 折扣率法
   * @param {boolean} [opts.isYuan] 内蒙古经济标（元）
   * @param {string} [opts.unit] 表头单位：'wan' / 'yuan' / 'pct' / ''
   * @param {boolean} [opts.percent] 该单元格是否为 Excel 百分比格式
   * @returns {number} 无法解析返回 NaN
   */
  function parsePrice(raw, opts) {
    opts = opts || {};
    if (raw === null || raw === undefined || raw === '') return NaN;

    if (typeof raw === 'number') {
      if (!isFinite(raw) || raw <= 0) return NaN;
      if (opts.isDiscount) {
        // Excel 百分比单元格的底层值常为 0.85（显示 85%）。
        // 优先信任单元格格式；取不到格式时沿用“≤2 视为小数”的兜底。
        var dv = (opts.percent === true || raw <= 2) ? raw * 100 : raw;
        return round(dv, 6);
      }
      var v = raw;
      if (opts.isYuan) {
        if (opts.unit === 'wan') v = raw * 10000;
      } else if (opts.unit === 'yuan') {
        v = raw / 10000;
      }
      return isFinite(v) && v > 0 ? round(v, 6) : NaN;
    }

    var s = toHalfWidth(String(raw))
      .replace(/[￥¥$]/g, '')
      .replace(/[\s,，]/g, '');
    if (!s) return NaN;
    // 明确表示未报价/废标的文字，不能从里面抠出数字来当报价
    if (/不开标|未开标|未报价|无报价|放弃|废标|流标/.test(s)) return NaN;
    // 纯括号说明或占位符
    if (/^[-—–/／]+$/.test(s)) return NaN;

    var numMatch = s.match(/-?(?:\d+(?:\.\d+)?|\.\d+)/);
    if (!numMatch) return NaN;
    var n = parseFloat(numMatch[0]);
    if (!isFinite(n) || n <= 0) return NaN;

    if (opts.isDiscount) {
      // 字符串带 % 时已经是百分数口径（如 98.5% -> 98.5），不二次放大；
      // 字符串不带 % 也维持原数值（如手工录入 0.75 视为 0.75%），避免覆盖现有习惯。
      return round(n, 6);
    }

    var hasWan = /万/.test(s);
    var hasYuan = /元/.test(s);
    if (opts.isYuan) {
      if (hasWan) n = n * 10000;
      else if (!hasYuan && opts.unit === 'wan') n = n * 10000;
    } else {
      if (hasWan) { /* 已是万元 */ }
      else if (hasYuan || opts.unit === 'yuan') n = n / 10000;
    }
    return isFinite(n) && n > 0 ? round(n, 6) : NaN;
  }

  /* ------------------------- 表头识别 ------------------------- */

  /** 统一列名归类（开标记录表口径） */
  function classifyHeader(value) {
    var s = String(value == null ? '' : value).replace(/\s+/g, '');
    if (!s) return '';
    // 编号类最先判，否则「分标编号」会抢走「分标名称」
    if (/分标编号|标段编号|标包编号|采购编号|招标编号|项目编号/.test(s)) return 'sectionCode';
    // 分包最先判，否则「分包名称」会被当成投标人
    if (/分包|包号|标包|包名称/.test(s)) return 'packageName';
    if (/分标|标段/.test(s)) return 'section';
    if (/^(投标人|供应商|投标单位|厂家|厂商|公司|单位)?名称$/.test(s)) return 'bidder';
    if (/投标人|供应商|投标单位|厂家名称|生产厂家|厂商|公司名称|单位名称|制造商/.test(s)) return 'bidder';
    if (/投标价格|投标报价|评标价|报价|价格|金额|总价/.test(s)) return 'price';
    if (/折扣率|折扣|费率/.test(s)) return 'rate';
    return '';
  }

  /**
   * 在若干行内查找最佳表头行：命中的字段越多越好，必须同时识别到投标人与报价列。
   * @param {Array<Array>} rows
   * @param {number} [maxScan=20]
   */
  function findHeader(rows, maxScan) {
    var best = { index: -1, map: null, score: 0 };
    var limit = Math.min(rows.length, maxScan || 20);
    for (var i = 0; i < limit; i++) {
      var map = {};
      var score = 0;
      (rows[i] || []).forEach(function (cell, ci) {
        var key = classifyHeader(cell);
        if (key && map[key] === undefined) {
          map[key] = ci;
          score += 1;
        }
      });
      if (map.price === undefined && map.rate !== undefined) map.price = map.rate;
      if (map.bidder !== undefined && map.price !== undefined && score > best.score) {
        best = { index: i, map: map, score: score };
      }
    }
    return best;
  }

  /**
   * 没有表头时的列推断：数字列当报价、最长中文列当投标人、含“包”的列当分包、首列当分标。
   * 同时返回 packageName 与 pkg，兼容单表/多标段两种字段命名。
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
        else if (priceCol < 0 && /^\d[\d.,]*$/.test(s) && parsePrice(s, {}) > 0) priceCol = c;
        if (s.length > bidderLen && /[\u4e00-\u9fa5]/.test(s)) { bidderLen = s.length; bidderCol = c; }
      }
      if (priceCol < 0 || bidderCol < 0 || bidderCol === priceCol) continue;
      var pkgCol = -1;
      for (var k = 1; k < row.length; k++) {
        if (k === bidderCol || k === priceCol) continue;
        if (/包|标段/.test(String(row[k] == null ? '' : row[k]))) { pkgCol = k; break; }
      }
      if (pkgCol < 0 && row.length >= 4) pkgCol = 1;
      return {
        index: i,
        map: { section: 0, packageName: pkgCol, pkg: pkgCol, bidder: bidderCol, price: priceCol },
        score: 2
      };
    }
    return { index: -1, map: null, score: 0 };
  }

  function fileSignature(file) {
    if (!file) return '';
    return [file.name || '', file.size || 0, file.lastModified || 0].join('|');
  }

  function normText(s) {
    return String(s == null ? '' : s).toLowerCase().replace(/[\s\u3000（）()_\-—–]/g, '');
  }

  /** 「第一/第二/第三」或「1/2/3」统一成数字，取不到返回 0 */
  function rankNumber(text) {
    var t = String(text == null ? '' : text).trim();
    var m = t.match(/第\s*([一二三四五六七八九十])\s*名?/);
    if (m) {
      var map = { '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10 };
      return map[m[1]] || 0;
    }
    var n = t.replace(/[^\d]/g, '');
    return n ? parseInt(n, 10) : 0;
  }

  /**
   * 汇总多个标包的基准价，用于「关注厂家」表头信息块。
   * 所有包同值（且同为折扣率/同金额口径）时显示该数值（不带 %，单位在列头/方法名中体现）；
   * 无有效基准价返回空；多包基准价不同则提示看下方基准价列，避免单值误导。
   * items: [{ base, baseOk, rate }]
   */
  function summarizeBasePrices(items) {
    var values = [];
    (items || []).forEach(function (it) {
      if (!it || !it.baseOk || !isFinite(it.base)) return;
      values.push({ v: round(it.base, 6), rate: !!it.rate });
    });
    if (!values.length) return '';
    var first = values[0];
    var same = values.every(function (x) {
      return x.rate === first.rate && Math.abs(x.v - first.v) <= 1e-9;
    });
    if (!same) return '见下表';
    return String(first.v);
  }

  /**
   * 从 PDF 提取的文本行里识别项目名称与招标编号。
   * 公示顶部通常是“项目名称标题块 + 推荐的中标候选人(名单/原因)公示”，
   * 正文又会重复项目名称并接上“的评标工作已经结束……”。
   * 优先取标题块，并在标题/正文分界处截断；标题缺失时用正文兜底。
   * @param {string[]} lines PDF 文本行
   * @param {string} [fileName] 无法识别时的回退名称
   */
  function parseProjectInfo(lines, fileName) {
    lines = lines || [];
    var text = lines.join('\n');
    var m = text.match(/招标编号[:：]?\s*([A-Za-z0-9\u4e00-\u9fa5\-\/\.]+)/);
    var code = m ? m[1].replace(/[）)]+$/, '') : '';

    var HEADING_RE = /推荐的?中标候选人(?:名单|及否决原因)?公示|中标候选人(?:名单|及否决原因)?公示/;

    function findStartBefore(idx) {
      for (var j = idx; j >= 0; j--) {
        if (String(lines[j]).indexOf('国家电网有限公司') >= 0) return j;
      }
      return -1;
    }

    function cutAtEnd(s) {
      // 项目名称后紧跟公示标题或说明正文，取最早的分界，避免把公告全文带进来。
      var boundary = s.length;
      var titleAt = s.search(/推荐的?中标候选人|中标候选人/);
      if (titleAt >= 0 && titleAt < boundary) boundary = titleAt;
      var workAt = s.search(/的?(?:评标|评审)工作/);
      if (workAt >= 0 && workAt < boundary) boundary = workAt;
      return s.slice(0, boundary);
    }

    var project = '';
    var titleIdx = -1;
    for (var i = 0; i < lines.length; i++) {
      if (HEADING_RE.test(String(lines[i]))) { titleIdx = i; break; }
    }
    if (titleIdx >= 0) {
      var start = findStartBefore(titleIdx);
      if (start >= 0) project = cutAtEnd(lines.slice(start, titleIdx + 1).join(''));
    }
    if (!project) {
      var workIdx = -1;
      for (var k = 0; k < lines.length; k++) {
        if (/的?(?:评标|评审)工作/.test(String(lines[k]))) { workIdx = k; break; }
      }
      if (workIdx >= 0) {
        var start2 = findStartBefore(workIdx);
        if (start2 >= 0) project = cutAtEnd(lines.slice(start2, workIdx + 1).join(''));
      }
    }
    if (!project) {
      var start3 = -1;
      for (var s = 0; s < lines.length; s++) {
        if (String(lines[s]).indexOf('国家电网有限公司') >= 0) { start3 = s; break; }
      }
      if (start3 >= 0) project = cutAtEnd(lines.slice(start3, Math.min(lines.length, start3 + 12)).join(''));
    }
    project = project.replace(/\s+/g, '').replace(/[，。；;、]+$/, '').trim();
    if (!project) project = String(fileName || '').replace(/\.[^.]+$/, '');
    return { project: project, code: code };
  }

  return {
    parsePrice: parsePrice,
    headerUnit: headerUnit,
    classifyHeader: classifyHeader,
    findHeader: findHeader,
    guessColumns: guessColumns,
    fileSignature: fileSignature,
    normText: normText,
    rankNumber: rankNumber,
    summarizeBasePrices: summarizeBasePrices,
    parseProjectInfo: parseProjectInfo,
    round: round
  };
});
