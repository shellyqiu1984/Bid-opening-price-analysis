/*
 * 批量开标价格分析引擎 v2
 * ---------------------------------------------------------------
 * 支持 6 种评标办法（均为纯函数，可在浏览器或 Node 中复用）：
 *   1. interval_amount  区间平均价浮动法（金额）
 *   2. interval_rate    区间平均价浮动法（折扣率）
 *   3. curve_amount     区间平均下浮双边曲线算法（金额）
 *   4. curve_rate       区间平均下浮双边曲线算法（折扣率）
 *   5. composite        区间复合平均价浮动法
 *   6. inner_mongolia   内蒙古电力经济标
 *
 * 金额单位：万元（内蒙古为元）；折扣率单位：%
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.BatchEngine = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  /* ------------------------- 方法元数据 ------------------------- */

  var METHOD_META = {
    interval_amount: {
      key: 'interval_amount', name: '区间平均价浮动法（金额）', short: '区间平均价浮动法(金额)',
      unit: '万元', kind: 'interval', rate: false, abnormal: 1000, cap: 'amount',
      labelA1: 'A1', labelA2: 'A2', weightPoints: false, showPercent: true
    },
    interval_rate: {
      key: 'interval_rate', name: '区间平均价浮动法（折扣率）', short: '区间平均价浮动法(折扣率)',
      unit: '%', kind: 'interval', rate: true, abnormal: 100, cap: 'rate',
      labelA1: 'A均(去极值)', labelA2: 'A有效', weightPoints: false, showPercent: true
    },
    curve_amount: {
      key: 'curve_amount', name: '区间平均下浮双边曲线算法（金额）', short: '区间平均下浮双边曲线算法(金额)',
      unit: '万元', kind: 'curve', rate: false, abnormal: 1000, cap: 'amount',
      labelA1: 'A1', labelA2: 'A2区间', weightPoints: false, showPercent: true
    },
    curve_rate: {
      key: 'curve_rate', name: '区间平均下浮双边曲线算法（折扣率）', short: '区间平均下浮双边曲线算法(折扣率)',
      unit: '%', kind: 'curve', rate: true, abnormal: 100, cap: 'rate',
      labelA1: 'A1', labelA2: 'A2区间', weightPoints: false, showPercent: true
    },
    composite: {
      key: 'composite', name: '区间复合平均价浮动法', short: '区间复合平均价浮动法',
      unit: '万元', kind: 'composite', rate: false, abnormal: 1000, cap: 'amount',
      labelA1: 'A均', labelA2: 'A区间', weightPoints: false, showPercent: true
    },
    inner_mongolia: {
      key: 'inner_mongolia', name: '内蒙古电力经济标', short: '内蒙古电力经济标',
      unit: '元', kind: 'mongolia', rate: false, abnormal: 1000, cap: 'amount',
      labelA1: 'X1', labelA2: 'X2', weightPoints: true, showPercent: false
    }
  };

  var METHOD_KEYS = Object.keys(METHOD_META);

  /* 各方法的默认参数（页面与批量页共用，保证口径一致） */
  var METHOD_DEFAULTS = {
    interval_amount: {
      method: 'interval_amount', w1: -15, w2: 10, n1: 2, n2: 0.1, cRate: 0.75,
      floatDir: 'minus', cap: 0, rateCap: 100, weight: 40, round2: true, abnormalFactor: 1000
    },
    interval_rate: {
      method: 'interval_rate', w1: -15, w2: 10, n1: 15, n2: 3, cRate: 0,
      floatDir: 'minus', cap: 0, rateCap: 100, weight: 40, round2: true, abnormalFactor: 100
    },
    curve_amount: {
      method: 'curve_amount', f1: 0.85, f2: 1.15, downA: 2, powN: 1.2, powM: 0.8,
      cap: 0, rateCap: 100, weight: 40, round2: true, abnormalFactor: 1000
    },
    curve_rate: {
      method: 'curve_rate', f1: 0.85, f2: 1.15, downA: 2, powN: 1.2, powM: 0.8,
      cap: 0, rateCap: 100, weight: 40, round2: true, abnormalFactor: 100
    },
    composite: {
      method: 'composite', w1: -15, w2: 10, n1: 1.5, n2: 1, cRate: 0,
      floatDir: 'plus', cap: 0, rateCap: 100, weight: 50, round2: true, abnormalFactor: 1000
    },
    inner_mongolia: {
      method: 'inner_mongolia', w1: -15, w2: 5, imFloat: 0.5, n1: 0.6, n2: 0.5,
      floatDir: 'plus', cap: 0, rateCap: 100, weight: 50, round2: true, abnormalFactor: 1000
    }
  };

  var DEFAULTS = {
    method: 'interval_amount',
    // 区间系数（interval / composite 的 a、b；内蒙古固定 -15 / +5，仅作显示）
    w1: -15,
    w2: 10,
    n1: 2,
    n2: 0.1,
    cRate: 0.75,
    floatDir: 'minus',
    cap: 0,
    rateCap: 100,
    weight: 40,
    round2: true,
    abnormalFactor: 1000,
    // 双边曲线
    f1: 0.85,
    f2: 1.15,
    downA: 2,     // 下浮比例 a（%）
    powN: 1.2,    // 报价 ≥ 基准价时的曲线指数 n
    powM: 0.8,    // 报价 < 基准价时的曲线指数 m
    // 内蒙古电力经济标
    imFloat: 0.5  // 开标现场抽取的浮动系数（%），-3～+2，除 0 档
  };

  /* ------------------------- 基础工具 ------------------------- */

  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    if (v === null || v === undefined) return NaN;
    var s = String(v)
      .replace(/[０-９]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); })
      .replace(/．/g, '.')
      .replace(/[－−]/g, '-')
      .replace(/[,，\s]/g, '')
      .replace(/[%％]$/, '');
    if (s === '') return NaN;
    var n = Number(s);
    return isFinite(n) ? n : NaN;
  }

  function round(x, d) {
    if (!isFinite(x)) return 0;
    var f = Math.pow(10, d == null ? 2 : d);
    return Math.round((x + (x >= 0 ? 1 : -1) * Number.EPSILON) * f) / f;
  }

  function clamp(x, lo, hi) { return Math.min(hi, Math.max(lo, x)); }

  function avg(arr) {
    if (!arr.length) return NaN;
    return arr.reduce(function (a, b) { return a + b; }, 0) / arr.length;
  }

  function median(arr) {
    if (!arr.length) return NaN;
    var a = arr.slice().sort(function (x, y) { return x - y; });
    var mid = Math.floor(a.length / 2);
    return a.length % 2 ? a[mid] : (a[mid - 1] + a[mid]) / 2;
  }

  function methodMeta(method) {
    return METHOD_META[method] || METHOD_META.interval_amount;
  }

  function normalizeParams(input) {
    var p = Object.assign({}, DEFAULTS, input || {});
    ['w1', 'w2', 'n1', 'n2', 'cRate', 'cap', 'rateCap', 'weight', 'abnormalFactor',
      'f1', 'f2', 'downA', 'powN', 'powM', 'imFloat'].forEach(function (k) {
      var v = num(p[k]);
      p[k] = isFinite(v) ? v : DEFAULTS[k];
    });
    p.method = METHOD_META[p.method] ? p.method : 'interval_amount';
    p.w1 = clamp(p.w1, -100, 100);
    p.w2 = clamp(p.w2, -100, 100);
    p.n1 = Math.max(0, p.n1);
    p.n2 = Math.max(0, p.n2);
    p.cRate = clamp(p.cRate, -100, 100);
    p.cap = Math.max(0, p.cap);
    p.rateCap = clamp(p.rateCap, 0, 10000);
    p.weight = clamp(p.weight, 0, 100);
    p.abnormalFactor = Math.max(1, p.abnormalFactor);
    p.f1 = clamp(p.f1, 0.01, 10);
    p.f2 = clamp(p.f2, 0.01, 10);
    p.downA = clamp(p.downA, -100, 100);
    p.powN = clamp(p.powN, 0, 20);
    p.powM = clamp(p.powM, 0, 20);
    p.imFloat = clamp(p.imFloat, -100, 100);
    p.floatDir = p.floatDir === 'plus' ? 'plus' : 'minus';
    p.round2 = p.round2 !== false;
    return p;
  }

  /** 基准价系数：B = A × factor */
  function baseFactor(p) {
    var kind = methodMeta(p.method).kind;
    if (kind === 'curve') return 1 - p.downA / 100;
    if (p.method === 'inner_mongolia') return 1 + p.imFloat / 100;
    return p.floatDir === 'plus' ? 1 + p.cRate / 100 : 1 - p.cRate / 100;
  }

  function cEffect(p) { return baseFactor(p) - 1; }

  /** 浮动系数的文字说明 */
  function describeC(p) {
    var kind = methodMeta(p.method).kind;
    var e = cEffect(p) * 100;
    if (Math.abs(e) < 1e-9) return kind === 'mongolia' ? '不浮动' : '不下浮';
    if (kind === 'curve') return '下浮 ' + Math.abs(p.downA).toFixed(2) + '%';
    return (e < 0 ? '下浮 ' : '上浮 ') + Math.abs(e).toFixed(2) + '%';
  }

  /** 分包排序键：抽出包号里的数字，未分包的排最后 */
  function pkgSortKey(name) {
    var s = String(name == null ? '' : name);
    var m = s.match(/\d+/);
    return { num: m ? parseInt(m[0], 10) : Number.MAX_SAFE_INTEGER, text: s };
  }

  /** 按包号自然排序：包1 < 包2 < 包10 */
  function comparePackageNames(a, b) {
    var ka = pkgSortKey(a);
    var kb = pkgSortKey(b);
    if (ka.num !== kb.num) return ka.num - kb.num;
    return ka.text.localeCompare(kb.text, 'zh-CN');
  }

  /** 按初评合格家数返回去极值数量与档位说明（仅区间平均价浮动法使用） */
  function cutCounts(n) {
    if (n <= 5) return { high: 0, low: 0, bracket: '≤5' };
    if (n <= 10) return { high: 1, low: 1, bracket: '6–10' };
    if (n <= 20) return { high: 2, low: 1, bracket: '11–20' };
    if (n <= 30) return { high: 3, low: 2, bracket: '21–30' };
    return { high: 4, low: 3, bracket: '>30' };
  }

  /* ------------------------- 单包计算 ------------------------- */

  /**
   * 计算单个标包
   * @param {Array} rows [{bidder, price, section, packageName}]
   * @param {Object} paramsInput
   * @param {Object} meta {section, packageName}
   */
  function computePackage(rows, paramsInput, meta) {
    var p = normalizeParams(paramsInput);
    meta = meta || {};

    var mm = methodMeta(p.method);
    var kind = mm.kind;
    var isRate = mm.rate;
    var limit = isRate ? p.rateCap : p.cap;
    var abnFactor = mm.abnormal;
    var limitLabel = isRate ? '最高折扣率' : '最高投标价';
    var unit = mm.unit;

    var items = (rows || []).map(function (r, i) {
      return {
        id: r.id || ('r' + i),
        bidder: String(r.bidder == null ? '' : r.bidder).trim() || ('投标人' + (i + 1)),
        price: num(r.price),
        section: String(r.section == null ? '' : r.section).trim(),
        packageName: String(r.packageName == null ? '' : r.packageName).trim(),
        valid: true,
        effective: false,
        reason: ''
      };
    });

    // 1. 超最高限价 / 超最高折扣率 / 报价无效
    items.forEach(function (it) {
      if (!isFinite(it.price) || it.price <= 0) {
        it.valid = false;
        it.reason = '报价无效';
      } else if (limit > 0 && it.price > limit + 1e-9) {
        it.valid = false;
        it.reason = '超' + limitLabel;
      }
    });

    // 2. 异常报价：比其余投标人均价高/低规定倍数以上
    var candidates = items.filter(function (it) { return it.valid; });
    var flags = candidates.map(function (it) {
      var others = candidates.filter(function (x) { return x !== it; });
      if (!others.length) return false;
      var m = avg(others.map(function (x) { return x.price; }));
      if (!(m > 0)) return false;
      return it.price >= m * abnFactor || it.price <= m / abnFactor;
    });

    // 小包中若两家互相把对方放大为“异常”，改用中位数识别更异常的一家，避免全部废标
    if (candidates.length > 1 && flags.every(Boolean)) {
      var med = median(candidates.map(function (x) { return x.price; }));
      var medFlags = candidates.map(function (it) {
        return med > 0 && (it.price >= med * abnFactor || it.price <= med / abnFactor);
      });
      flags = medFlags.some(Boolean) ? medFlags : flags;
      if (flags.every(Boolean)) {
        var worst = 0;
        var worstDist = -1;
        candidates.forEach(function (it, i) {
          var dist = Math.abs(Math.log(it.price / med));
          if (dist > worstDist) { worstDist = dist; worst = i; }
        });
        flags = candidates.map(function (_, i) { return i === worst; });
      }
    }

    candidates.forEach(function (it, i) {
      if (flags[i]) {
        it.valid = false;
        it.reason = '异常报价';
      }
    });

    var valid = items.filter(function (it) { return it.valid; })
      .sort(function (a, b) { return a.price - b.price; });
    var n = valid.length;
    var factor = baseFactor(p);

    /* ---------- 3. 按方法确定 A 值与基准价 ---------- */
    var calc = null;

    if (kind === 'interval') {
      calc = calcInterval(valid, p);
    } else if (kind === 'curve') {
      calc = calcCurve(valid, p);
    } else if (kind === 'composite') {
      calc = calcComposite(valid, p);
    } else {
      calc = calcMongolia(valid, p);
    }

    var a1 = calc.a1;
    var a2 = calc.a2;
    var lo = calc.lo;
    var hi = calc.hi;
    var effectiveItems = calc.effectiveItems || [];
    var base = a2 * factor;
    var baseOk = isFinite(base) && base > 0;

    var effectiveSet = new Set(effectiveItems);
    items.forEach(function (it) { it.effective = effectiveSet.has(it); });

    /* ---------- 4. 得分 ---------- */
    var scored = items.map(function (it) {
      var out = Object.assign({}, it);
      out.priceScore = 0;
      out.finalScore = 0;
      out.dev = null;
      out.rank = null;
      if (!it.valid || !baseOk) return out;

      var dev = (it.price - base) / base;
      var raw;

      if (kind === 'curve') {
        raw = it.price >= base
          ? Math.pow(base / it.price, p.powN) * 100
          : Math.pow(it.price / base, p.powM) * 100;
      } else if (kind === 'mongolia') {
        var dev4 = round(dev, 4);
        var mult = dev4 >= 0 ? p.n1 : p.n2;
        raw = Math.max(0, p.weight - 100 * mult * Math.abs(dev4));
        out.dev = dev4;
      } else {
        var mult2 = it.price >= base ? p.n1 : p.n2;
        raw = Math.max(0, 100 - 100 * mult2 * Math.abs(dev));
      }

      if (out.dev == null) out.dev = dev;
      var rawOut = p.round2 ? round(raw, 2) : round(raw, 4);
      out.priceScore = rawOut;
      out.finalScore = mm.weightPoints
        ? rawOut
        : round(rawOut * p.weight / 100, p.round2 ? 2 : 4);
      return out;
    });

    /* ---------- 5. 排名 ---------- */
    var ranking = scored.slice().sort(function (a, b) {
      if (a.valid !== b.valid) return a.valid ? -1 : 1;
      if (b.finalScore !== a.finalScore) return b.finalScore - a.finalScore;
      if (b.priceScore !== a.priceScore) return b.priceScore - a.priceScore;
      if (a.price !== b.price) return a.price - b.price;
      return String(a.bidder).localeCompare(String(b.bidder), 'zh-CN');
    });

    // 并列名次（密集排名）：最终得分相同并列同一名次，下一档名次 +1
    // 例：40分3家并列第1，39.99分5家并列第2，39.97分10家并列第3
    var lastScore = null;
    var lastRank = 0;
    ranking.forEach(function (r) {
      if (!r.valid || !baseOk) { r.rank = null; return; }
      if (lastScore === null || r.finalScore !== lastScore) {
        lastRank += 1;
        lastScore = r.finalScore;
      }
      r.rank = lastRank;
    });

    /* ---------- 6. 统计与提示 ---------- */
    var capInvalid = items.filter(function (x) { return x.reason === '超' + limitLabel; }).length;
    var abnormalCount = items.filter(function (x) { return x.reason === '异常报价'; }).length;
    var warnings = [];
    if (!n) {
      warnings.push({ level: 'error', text: '无有效投标人，无法计算基准价。' });
    } else {
      if (n < 3) warnings.push({ level: 'warn', text: '初评合格投标人不足 3 家，基准价代表性不足。' });
      if (!baseOk) warnings.push({ level: 'error', text: '基准价计算结果异常，请检查浮动系数。' });
      if (calc.fallback) warnings.push({ level: 'info', text: calc.fallbackText });
      if (capInvalid) warnings.push({ level: 'info', text: capInvalid + ' 家报价超过' + limitLabel + '，已按废标处理且不参与均值。' });
      if (abnormalCount) warnings.push({ level: 'info', text: abnormalCount + ' 家报价异常（高于/低于其余均价 ' + abnFactor + ' 倍），已按废标处理且不参与均值。' });
      if (calc.extraWarning) warnings.push({ level: 'info', text: calc.extraWarning });
    }

    return {
      method: p.method,
      kind: kind,
      methodName: mm.name,
      unit: unit,
      showPercent: mm.showPercent,
      weightPoints: mm.weightPoints,
      labelA1: mm.labelA1,
      labelA2: mm.labelA2,
      limit: limit,
      limitLabel: limitLabel,
      section: meta.section != null ? meta.section : (items[0] && items[0].section) || '未分标',
      packageName: meta.packageName != null ? meta.packageName : (items[0] && items[0].packageName) || '未分包',
      rows: ranking,
      count: items.length,
      validCount: n,
      invalidCount: items.length - n,
      capInvalid: capInvalid,
      abnormalCount: abnormalCount,
      cutHigh: calc.cutHigh,
      cutLow: calc.cutLow,
      bracket: calc.bracket,
      poolCount: calc.poolCount,
      effectiveCount: effectiveItems.length,
      fallback: !!calc.fallback,
      a1: a1,
      a2: a2,
      base: base,
      baseOk: baseOk,
      factor: factor,
      cEffect: cEffect(p),
      range: { lo: lo, hi: hi, w1: p.w1, w2: p.w2, used: calc.rangeUsed },
      winner: ranking.length && ranking[0].valid ? ranking[0] : null,
      warnings: warnings
    };
  }

  /* ---------- 各方法的 A 值 / 基准价核心 ---------- */

  /** 区间平均价浮动法：按人数去极值 → A1 → 区间 → A2 */
  function calcInterval(valid, p) {
    var n = valid.length;
    var cut = cutCounts(n);
    var poolItems = [];
    if (n > 0) {
      poolItems = valid.slice(cut.low, Math.max(cut.low, n - cut.high));
      if (!poolItems.length) poolItems = valid.slice();
    }
    var a1 = avg(poolItems.map(function (x) { return x.price; }));
    var lo = a1 * (1 + p.w1 / 100);
    var hi = a1 * (1 + p.w2 / 100);
    var inRange = poolItems.filter(function (it) {
      return it.price > lo + 1e-9 && it.price < hi - 1e-9;
    });
    var fallback = inRange.length === 0 && poolItems.length > 0;
    var effectiveItems = fallback ? poolItems.slice() : inRange;
    return {
      a1: a1,
      a2: avg(effectiveItems.map(function (x) { return x.price; })),
      lo: lo,
      hi: hi,
      rangeUsed: true,
      effectiveItems: effectiveItems,
      poolCount: poolItems.length,
      cutHigh: cut.high,
      cutLow: cut.low,
      bracket: cut.bracket,
      fallback: fallback,
      fallbackText: '区间内有效投标人为 0 家，已按规则取剩余全部投标人。'
    };
  }

  /** 双边曲线：A1 = 全部有效均值（不去极值）→ [F1×A1, F2×A1] → A2 */
  function calcCurve(valid, p) {
    var prices = valid.map(function (x) { return x.price; });
    var a1 = avg(prices);
    var lo = a1 * p.f1;
    var hi = a1 * p.f2;
    var inRange = valid.filter(function (it) {
      return it.price > lo + 1e-9 && it.price < hi - 1e-9;
    });
    var fallback = inRange.length === 0 && valid.length > 0;
    var effectiveItems = fallback ? [] : inRange;
    return {
      a1: a1,
      a2: fallback ? a1 : avg(inRange.map(function (x) { return x.price; })),
      lo: lo,
      hi: hi,
      rangeUsed: true,
      effectiveItems: effectiveItems,
      poolCount: valid.length,
      cutHigh: 0,
      cutLow: 0,
      bracket: '全部',
      fallback: fallback,
      fallbackText: '全部报价均落在 [' + p.f1 + 'A1, ' + p.f2 + 'A1] 之外，A2 退化为 A1。'
    };
  }

  /** 复合平均价：M≤5 直接用全体均值；M>5 判断区间 1 内是否有报价 */
  function calcComposite(valid, p) {
    var n = valid.length;
    var a1 = avg(valid.map(function (x) { return x.price; }));
    var lo = a1 * (1 + p.w1 / 100);
    var hi = a1 * (1 + p.w2 / 100);
    var useRange = n > 5;
    var inRange = useRange ? valid.filter(function (it) {
      return it.price > lo + 1e-9 && it.price < hi - 1e-9;
    }) : [];
    var usedRange = useRange && inRange.length > 0;
    var effectiveItems = usedRange ? inRange : [];
    var aUsed = usedRange ? avg(inRange.map(function (x) { return x.price; })) : a1;
    var note;
    if (!useRange) note = '投标人数 M ≤ 5，直接取全部报价算术平均值。';
    else if (usedRange) note = '区间 1 内有 ' + inRange.length + ' 家，取区间内算术平均值。';
    else note = '全部报价均在区间 1 之外（含临界值），取全部报价算术平均值。';
    return {
      a1: a1,
      a2: aUsed,
      lo: lo,
      hi: hi,
      rangeUsed: useRange,
      effectiveItems: effectiveItems,
      poolCount: n,
      cutHigh: 0,
      cutLow: 0,
      bracket: useRange ? '区间判断' : '≤5',
      fallback: false,
      fallbackText: note,
      extraWarning: note
    };
  }

  /** 内蒙古电力经济标：X1 → [-15%,+5%] 含本数 → X2 → X2×(1+浮动系数) */
  function calcMongolia(valid, p) {
    var prices = valid.map(function (x) { return x.price; });
    var x1 = avg(prices);
    var lo = x1 * (1 + p.w1 / 100);
    var hi = x1 * (1 + p.w2 / 100);
    var inRange = valid.filter(function (it) {
      return it.price >= lo - 1e-9 && it.price <= hi + 1e-9;
    });
    var fallback = inRange.length === 0 && valid.length > 0;
    return {
      a1: x1,
      a2: fallback ? x1 : avg(inRange.map(function (x) { return x.price; })),
      lo: lo,
      hi: hi,
      rangeUsed: true,
      effectiveItems: fallback ? [] : inRange,
      poolCount: valid.length,
      cutHigh: 0,
      cutLow: 0,
      bracket: '全部',
      fallback: fallback,
      fallbackText: '区间 [-15%, +5%]（含本数）内无报价，X2 取 X1。'
    };
  }

  /* ------------------------- 全部标包 ------------------------- */

  /**
   * 全部标包分析
   * @returns {{params, packages:Array, totals:Object}}
   */
  function analyzeAll(rows, paramsInput) {
    var p = normalizeParams(paramsInput);
    var groups = new Map();
    (rows || []).forEach(function (r, i) {
      var section = String(r.section == null ? '' : r.section).trim() || '未分标';
      var pkg = String(r.packageName == null ? '' : r.packageName).trim() || '未分包';
      var key = section + '\u0001' + pkg;
      if (!groups.has(key)) groups.set(key, { section: section, packageName: pkg, rows: [] });
      groups.get(key).rows.push(Object.assign({}, r, { id: r.id || ('r' + i) }));
    });

    var packages = Array.from(groups.values()).map(function (g) {
      return computePackage(g.rows, p, { section: g.section, packageName: g.packageName });
    });

    // 分标保持首次出现顺序，分标内按包号自然排序（包1、包2、…、包10）
    var sectionOrder = [];
    packages.forEach(function (pkg) {
      if (sectionOrder.indexOf(pkg.section) < 0) sectionOrder.push(pkg.section);
    });
    packages.sort(function (a, b) {
      var sa = sectionOrder.indexOf(a.section);
      var sb = sectionOrder.indexOf(b.section);
      if (sa !== sb) return sa - sb;
      return comparePackageNames(a.packageName, b.packageName);
    });

    var totals = { packages: packages.length, bidders: 0, valid: 0, invalid: 0 };
    packages.forEach(function (pkg) {
      totals.bidders += pkg.count;
      totals.valid += pkg.validCount;
      totals.invalid += pkg.invalidCount;
    });

    return { params: p, packages: packages, totals: totals };
  }

  return {
    DEFAULTS: DEFAULTS,
    METHOD_META: METHOD_META,
    METHOD_KEYS: METHOD_KEYS,
    METHOD_DEFAULTS: METHOD_DEFAULTS,
    methodMeta: methodMeta,
    num: num,
    round: round,
    normalizeParams: normalizeParams,
    baseFactor: baseFactor,
    cEffect: cEffect,
    describeC: describeC,
    cutCounts: cutCounts,
    pkgSortKey: pkgSortKey,
    comparePackageNames: comparePackageNames,
    computePackage: computePackage,
    analyzeAll: analyzeAll
  };
});
