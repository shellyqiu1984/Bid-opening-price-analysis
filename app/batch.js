(function () {
  'use strict';

  var E = window.BatchEngine;
  var X = window.XLSXLite;
  var P = window.ParseCommon;
  if (!E || !X || !P) {
    document.body.insertAdjacentHTML('beforeend', '<div style="padding:30px">脚本加载失败，请确认 batch-engine.js、xlsx-lite.js 与 parse-common.js 文件完整。</div>');
    return;
  }

  var LS_KEY = 'sgcc-batch/v2';
  var PRESET_KEY = 'sgcc-batch/params-preset/v1';
  var MAX_ROWS = 0;   // 0 表示不限制条数，显示用分页

  // 各方法默认参数由计算引擎统一提供，避免两处口径不一致
  var METHOD_DEFAULTS = E.METHOD_DEFAULTS;

  // 各方法在参数区显示的字段
  var METHOD_FIELDS = {
    interval_amount: ['w1', 'w2', 'n1', 'n2', 'c', 'dir', 'cap', 'weight', 'abnormal', 'round'],
    interval_rate: ['w1', 'w2', 'n1', 'n2', 'c', 'dir', 'cap', 'weight', 'round'],
    curve_amount: ['f1', 'f2', 'downA', 'powN', 'powM', 'cap', 'weight', 'round'],
    curve_rate: ['f1', 'f2', 'downA', 'powN', 'powM', 'cap', 'weight', 'round'],
    composite: ['w1', 'w2', 'n1', 'n2', 'c', 'dir', 'cap', 'weight', 'abnormal', 'round'],
    inner_mongolia: ['w1', 'w2', 'imFloat', 'n1', 'n2', 'cap', 'weight', 'round']
  };

  function emptyRowsByMethod() {
    var out = {};
    E.METHOD_KEYS.forEach(function (k) { out[k] = []; });
    return out;
  }

  function emptyMethodParams() {
    var out = {};
    E.METHOD_KEYS.forEach(function (k) { out[k] = E.normalizeParams(METHOD_DEFAULTS[k] || { method: k }); });
    return out;
  }

  var state = {
    projectName: '',
    projectDate: '',
    params: E.normalizeParams(E.DEFAULTS),
    methodParams: {},
    rows: [],
    rowsByMethod: emptyRowsByMethod(),
    page: 1,
    pageSize: 30,
    result: null,
    stale: false,
    marks: {},
    watch: [],
    onlyWatch: false,
    expanded: {},
    filters: { section: '', packageName: '', bidder: '' }
  };

  var el = {};
  var saveTimer = null;
  var filterTimer = null;

  /* ------------------------- 工具 ------------------------- */

  function $(id) { return document.getElementById(id); }

  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  function uid() { return 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6); }

  function fmt(n, d) {
    if (n == null || !isFinite(n)) return '—';
    var digits = d == null ? 2 : d;
    return Number(n).toFixed(digits);
  }

  function fmt6(n) { return fmt(n, 6); }

  function fmtPct(v) {
    if (v == null || !isFinite(v)) return '—';
    return (v >= 0 ? '+' : '') + v.toFixed(2) + '%';
  }

  function stamp() {
    var d = new Date();
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return '' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes());
  }

  function safeName(s) {
    return String(s || '未命名').replace(/[\\/:*?"<>|\s]+/g, '_').slice(0, 60);
  }

  function toast(msg, isErr) {
    var t = el.toast;
    t.textContent = msg;
    t.className = 'b-toast show' + (isErr ? ' err' : '');
    clearTimeout(toast._timer);
    toast._timer = setTimeout(function () { t.className = 'b-toast'; }, 2800);
  }

  function downloadBlob(bytes, filename) {
    var blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      URL.revokeObjectURL(url);
      a.remove();
    }, 300);
  }

  function pkgKey(p) { return p.section + '\u0001' + p.packageName; }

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
    state.rows.forEach(function (r) { if (r.bidder) set.set(r.bidder, 1); });
    return Array.from(set.keys()).sort(function (a, b) { return a.localeCompare(b, 'zh-CN'); });
  }

  function refreshBidderList() {
    var dl = $('bidderList');
    if (!dl) return;
    dl.innerHTML = collectBidders().slice(0, 5000).map(function (n) {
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
    renderEntry();
    if (state.result) renderPkgList();
    toast('已关注：' + v);
  }

  function removeWatchName(name) {
    state.watch = state.watch.filter(function (x) { return x !== name; });
    saveWatch();
    renderWatch();
    renderEntry();
    if (state.result) renderPkgList();
  }
  function meta() { return E.methodMeta(state.params.method); }
  /** 录入表按「分标名称 → 包号」排序，同一包的厂家排在一起 */
  function sortRowsByGroup() {
    state.rows.sort(function (a, b) {
      var sa = String(a.section == null ? '' : a.section).trim();
      var sb = String(b.section == null ? '' : b.section).trim();
      if (sa !== sb) return sa.localeCompare(sb, 'zh-CN');
      return E.comparePackageNames(a.packageName, b.packageName);
    });
  }

  function isRate() { return meta().rate; }
  function isYuan() { return meta().unit === '元'; }
  function unitText() { return meta().unit; }
  function priceLabel() {
    var mm = meta();
    if (mm.rate) return '折扣率(%)';
    return '投标价格(' + mm.unit + ')';
  }

  /* ------------------------- 初始化 ------------------------- */

  function init() {
    el.toast = $('toast');
    el.entryBody = $('entryBody');
    el.entryEmpty = $('entryEmpty');
    el.entryWrap = $('entryWrap');
    el.rowCount = $('rowCount');
    el.importStatus = $('importStatus');
    el.pager = $('pager');
    el.pageSize = $('pageSize');
    el.pageInfo = $('pageInfo');
    el.pageNums = $('pageNums');
    el.pagePrev = $('pagePrev');
    el.pageNext = $('pageNext');
    el.pageJump = $('pageJump');
    el.calcBtn = $('calcBtn');
    el.resultsCard = $('resultsCard');
    el.resultSub = $('resultSub');
    el.overview = $('overview');
    el.currentParams = $('currentParams');
    el.pkgList = $('pkgList');
    el.filterSection = $('filterSection');
    el.filterPackage = $('filterPackage');
    el.filterBidder = $('filterBidder');
    el.filterSummary = $('filterSummary');
    el.staleBanner = $('staleBanner');
    el.exportAll = $('exportAll');
    el.ruleParamsAmount = $('ruleParamsAmount');
    el.ruleParamsRate = $('ruleParamsRate');
    el.rulesAmount = $('rulesAmount');
    el.rulesRate = $('rulesRate');
    el.rulesTitle = $('rulesTitle');
    el.rulesDialog = $('rulesDialog');
    el.fileInput = $('fileInput');
    el.saveParams = $('saveParams');
    el.loadParams = $('loadParams');
    el.methodDesc = $('methodDesc');
    el.capLabel = $('capLabel');
    el.capHint = $('capHint');
    el.n1Label = $('n1Label');
    el.n1Hint = $('n1Hint');
    el.n2Label = $('n2Label');
    el.n2Hint = $('n2Hint');
    el.priceHeader = $('priceHeader');
    el.entryHint = $('entryHint');

    bindEvents();

    var saved = loadState();
    if (saved && saved.params) {
      state.params = E.normalizeParams(saved.params);
      state.projectName = saved.projectName || '';
      state.projectDate = saved.projectDate || '';
    }
    state.methodParams = emptyMethodParams();
    state.rowsByMethod = emptyRowsByMethod();
    state.methodParams[state.params.method] = state.params;
    state.projectName = '';
    state.rows = [];
    state.rowsByMethod[state.params.method] = state.rows;
    state.page = 1;
    el.importStatus.textContent = '请导入开标记录（' + priceLabel() + '），或点击“添加投标人”手工录入';

    var savedWatch = readWatch();
    state.watch = savedWatch.list;
    state.onlyWatch = savedWatch.only;
    renderWatch();

    fillParams();
    applyMethodUI();
    renderEntry();
    updateCHint();
    updatePresetUI();
    saveState();
  }

  function normalizeRow(r, i) {
    return {
      id: r.id || uid(),
      section: r.section == null ? '' : String(r.section),
      packageName: r.packageName == null ? '' : String(r.packageName),
      bidder: r.bidder == null ? '' : String(r.bidder),
      price: r.price == null ? '' : r.price
    };
  }

  /* ------------------------- 参数 ------------------------- */

  function setImFloat(value) {
    var sel = $('pImFloat');
    var v = String(value);
    var hit = Array.prototype.some.call(sel.options, function (o) { return o.value === v; });
    if (!hit) {
      var target = Number(value);
      var best = sel.options[0];
      var bestDist = Infinity;
      Array.prototype.forEach.call(sel.options, function (o) {
        var d = Math.abs(Number(o.value) - target);
        if (d < bestDist) { bestDist = d; best = o; }
      });
      v = best.value;
    }
    sel.value = v;
  }

  function fillParams() {
    var p = state.params;
    var rate = isRate();
    $('pProject').value = state.projectName || '';
    if ($('pDate')) $('pDate').value = state.projectDate || '';
    $('pW1').value = p.w1;
    $('pW2').value = p.w2;
    $('pF1').value = p.f1;
    $('pF2').value = p.f2;
    $('pDownA').value = p.downA;
    $('pPowN').value = p.powN;
    $('pPowM').value = p.powM;
    setImFloat(p.imFloat);
    $('pN1').value = p.n1;
    $('pN2').value = p.n2;
    $('pC').value = p.cRate;
    $('pDir').value = p.floatDir;
    $('pCap').value = rate ? p.rateCap : p.cap;
    $('pWeight').value = p.weight;
    $('pAbnormal').value = rate ? 100 : p.abnormalFactor;
    $('pRound').checked = p.round2 !== false;
  }

  function readParams() {
    var rate = isRate();
    var capValue = $('pCap').value;
    state.params = E.normalizeParams({
      method: state.params.method,
      w1: $('pW1').value,
      w2: $('pW2').value,
      f1: $('pF1').value,
      f2: $('pF2').value,
      downA: $('pDownA').value,
      powN: $('pPowN').value,
      powM: $('pPowM').value,
      imFloat: $('pImFloat').value,
      n1: $('pN1').value,
      n2: $('pN2').value,
      cRate: $('pC').value,
      floatDir: $('pDir').value,
      cap: rate ? state.params.cap : capValue,
      rateCap: rate ? capValue : state.params.rateCap,
      weight: $('pWeight').value,
      abnormalFactor: rate ? 100 : $('pAbnormal').value,
      round2: $('pRound').checked
    });
    updateCHint();
    return state.params;
  }

  function applyMethodUI() {
    var mm = meta();
    var method = state.params.method;

    document.querySelectorAll('.b-method').forEach(function (card) {
      card.classList.toggle('active', card.getAttribute('data-method') === method);
      card.classList.remove('disabled');
      var soon = card.querySelector('.b-soon');
      if (soon) soon.parentNode.removeChild(soon);
    });

    var show = METHOD_FIELDS[method] || [];
    document.querySelectorAll('#paramGrid [data-p]').forEach(function (node) {
      node.hidden = show.indexOf(node.getAttribute('data-p')) < 0;
    });

    el.methodDesc.textContent = '当前项目：' + mm.name;

    var rate = mm.rate;
    var kind = mm.kind;
    var priceWord = rate ? '折扣率' : '报价';

    $('w1Label').textContent = kind === 'composite' ? '区间下限系数 a(%)'
      : (method === 'inner_mongolia' ? '区间下限(%)（含本数）' : '区间下限系数 W1(%)');
    $('w2Label').textContent = kind === 'composite' ? '区间上限系数 b(%)'
      : (method === 'inner_mongolia' ? '区间上限(%)（含本数）' : '区间上限系数 W2(%)');
    $('w1Hint').textContent = method === 'inner_mongolia' ? '内蒙古规则固定 [-15%, +5%]，含本数'
      : '如 -15 表示下浮 15%';
    $('w2Hint').textContent = method === 'inner_mongolia' ? '等于边界的报价计入区间内'
      : '如 10 表示上浮 10%';

    el.n1Label.textContent = method === 'inner_mongolia' ? 'N1 每高于基准价 1% 扣分'
      : (rate ? '折扣率 ≥ 基准价扣分 n1' : '报价 ≥ 基准价扣分 n1');
    el.n2Label.textContent = method === 'inner_mongolia' ? 'N2 每低于基准价 1% 扣分'
      : (rate ? '折扣率 < 基准价扣分 n2' : '报价 < 基准价扣分 n2');
    el.n1Hint.textContent = method === 'inner_mongolia' ? '内蒙古默认 0.6' : '每高于基准价 1% 扣 n1 分';
    el.n2Hint.textContent = method === 'inner_mongolia' ? '内蒙古默认 0.5' : '每低于基准价 1% 扣 n2 分';

    el.capLabel.textContent = rate ? '最高折扣率(%)'
      : (method === 'inner_mongolia' ? '最高投标价(元)' : '最高投标价(万元)');
    el.capHint.textContent = rate ? '超过此值直接废标；100 表示不限制'
      : '超过按废标；0 表示不限制';

    $('weightLabel').textContent = method === 'inner_mongolia' ? '价格权值(满分)' : '价格评分权重(%)';
    $('weightHint').textContent = method === 'inner_mongolia'
      ? '价格权值即本项满分，不再乘权重'
      : '最终得分 = 百分制 × 权重 / 100';

    $('pAbnormal').disabled = rate;
    $('pAbnormal').title = rate ? '折扣率法固定按 100 倍判断' : '';
    $('abnormalHint').textContent = rate ? '折扣率法固定按 100 倍判断' : '高于/低于其余均价该倍数即废标';

    el.priceHeader.textContent = priceLabel();
    el.entryHint.textContent = '支持 .xlsx / .csv，列：分标名称、分包名称、投标人名称、' + priceLabel();

    updateCHint();
  }

  function switchMethod(method, silent) {
    if (!E.METHOD_META[method]) {
      toast('未知的评标办法：' + method);
      return;
    }
    if (method === state.params.method) return;

    state.methodParams[state.params.method] = Object.assign({}, state.params);
    state.rowsByMethod[state.params.method] = state.rows;

    var target = E.normalizeParams(Object.assign({}, state.methodParams[method] || METHOD_DEFAULTS[method], { method: method }));
    state.params = target;
    state.methodParams[method] = target;
    state.rows = state.rowsByMethod[method] || [];
    state.rowsByMethod[method] = state.rows;

    state.result = null;
    state.stale = false;
    state.marks = {};
    state.expanded = {};
    state.page = 1;
    el.resultsCard.hidden = true;
    el.calcBtn.textContent = '开始计算';

    fillParams();
    applyMethodUI();
    el.importStatus.textContent = state.rows.length
      ? '当前方法已有 ' + state.rows.length + ' 行数据，重新计算即可'
      : '请导入开标记录（' + priceLabel() + '），或点击“添加投标人”手工录入';
    renderEntry();
    updateCHint();
    updatePresetUI();
    saveSoon();
    if (!silent) toast('已切换到' + meta().name);
  }

  function updateCHint() {
    var p = state.params;
    var mm = meta();
    var factor = E.baseFactor(p);
    var hint = $('cHint');
    var desc = E.describeC(p);
    var baseName = mm.kind === 'curve' ? 'A2'
      : (p.method === 'composite' ? 'A' : (p.method === 'inner_mongolia' ? 'X2' : 'A2'));
    if (!(factor > 0)) {
      hint.textContent = '系数异常：基准价将 ≤ 0，请调整浮动系数';
      hint.style.color = '#cf3f2f';
      return;
    }
    hint.style.color = '';
    hint.textContent = '当前：' + desc + '（基准价 = ' + baseName + ' × ' + factor.toFixed(4) + '）';
  }

  /* ------------------------- 参数保存 ------------------------- */

  function readPreset() {
    try {
      var raw = localStorage.getItem(PRESET_KEY);
      if (!raw) return null;
      var data = JSON.parse(raw);
      if (!data || data.version !== 1 || !data.params) return null;
      return data;
    } catch (err) {
      return null;
    }
  }

  function updatePresetUI() {
    var preset = readPreset();
    el.loadParams.disabled = !preset;
    el.loadParams.title = preset
      ? '上次保存：' + new Date(preset.savedAt).toLocaleString('zh-CN', { hour12: false })
      : '暂无保存的参数';
  }

  function paramSummary(p) {
    var kind = E.methodMeta(p.method).kind;
    if (kind === 'curve') {
      return 'F1 ' + p.f1 + ' · F2 ' + p.f2 + ' · a ' + p.downA + '%（' + E.describeC(p) + '）· n ' + p.powN + ' · m ' + p.powM;
    }
    if (p.method === 'inner_mongolia') {
      return '区间 ' + p.w1 + '%～' + p.w2 + '%（含本数）· 浮动 ' + E.describeC(p) +
        ' · N1 ' + p.n1 + ' · N2 ' + p.n2 + ' · 价格权值 ' + p.weight + ' 分';
    }
    return 'W1 ' + p.w1 + '% · W2 ' + p.w2 + '% · n1 ' + p.n1 + ' · n2 ' + p.n2 +
      ' · C ' + p.cRate + '%（' + E.describeC(p) + '）';
  }

  function saveParamPreset() {
    var p = readParams();
    var data = {
      version: 1,
      savedAt: new Date().toISOString(),
      projectName: state.projectName,
      params: p
    };
    try {
      localStorage.setItem(PRESET_KEY, JSON.stringify(data));
    } catch (err) {
      toast('参数保存失败：' + err.message, true);
      return;
    }
    updatePresetUI();
    saveSoon();
    toast('参数已保存：' + paramSummary(p));
  }

  function loadParamPreset() {
    var preset = readPreset();
    if (!preset) {
      toast('还没有保存的参数', true);
      return;
    }
    var target = E.normalizeParams(preset.params);
    if (target.method !== state.params.method) switchMethod(target.method, true);
    state.params = target;
    state.methodParams[target.method] = target;
    fillParams();
    applyMethodUI();
    updateCHint();
    markStale();
    saveSoon();
    toast('已载入参数：' + new Date(preset.savedAt).toLocaleString('zh-CN', { hour12: false }));
  }

  function onParamChange(e) {
    var target = e.target;
    if (target.id === 'pProject') {
      state.projectName = target.value;
    } else if (target.id === 'pDate') {
      state.projectDate = target.value;
    } else {
      readParams();
    }
    markStale();
    saveSoon();
  }

  /* ------------------------- 录入 ------------------------- */

  function renderEntry() {
    var rows = state.rows;
    var total = rows.length;
    var size = state.pageSize;
    var totalPages = Math.max(1, Math.ceil(total / size));
    if (state.page > totalPages) state.page = totalPages;
    if (state.page < 1) state.page = 1;
    var start = (state.page - 1) * size;
    var displayRows = rows.slice(start, start + size);

    el.rowCount.textContent = total + ' 行';
    el.calcBtn.disabled = total === 0;
    el.entryEmpty.hidden = total > 0;
    el.pager.hidden = total === 0;

    if (!total) {
      el.entryBody.innerHTML = '';
      return;
    }

    var html = displayRows.map(function (r, i) {
      return '<tr data-id="' + esc(r.id) + '"' + (matchesWatch(r.bidder) ? ' class="hl"' : '') + '>'
        + '<td class="b-idx">' + (start + i + 1) + '</td>'
        + '<td><input class="b-cell" data-id="' + esc(r.id) + '" data-field="section" value="' + esc(r.section) + '" placeholder="分标名称" aria-label="分标名称"></td>'
        + '<td><input class="b-cell" data-id="' + esc(r.id) + '" data-field="packageName" value="' + esc(r.packageName) + '" placeholder="分包名称" aria-label="分包名称"></td>'
        + '<td><input class="b-cell bidder" data-id="' + esc(r.id) + '" data-field="bidder" value="' + esc(r.bidder) + '" placeholder="投标人名称" aria-label="投标人名称"></td>'
        + '<td><input class="b-cell num" data-id="' + esc(r.id) + '" data-field="price" value="' + esc(r.price) + '" placeholder="' + (isRate() ? '如 98.5 或 98.5%' : '数字或不开标') + '" inputmode="decimal" aria-label="' + (isRate() ? '折扣率' : '投标价格') + '"></td>'
        + '<td class="b-op"><button class="b-row-del" type="button" data-del="' + esc(r.id) + '" title="删除" aria-label="删除该行">×</button></td>'
        + '</tr>';
    }).join('');

    el.entryBody.innerHTML = html;
    renderPager(total, totalPages, start, displayRows.length);
  }

  function pageList(current, total) {
    if (total <= 7) {
      var all = [];
      for (var i = 1; i <= total; i++) all.push(i);
      return all;
    }
    if (current <= 4) return [1, 2, 3, 4, 5, 6, '...', total];
    if (current >= total - 3) {
      return [1, '...', total - 5, total - 4, total - 3, total - 2, total - 1, total];
    }
    return [1, '...', current - 1, current, current + 1, '...', total];
  }

  function renderPager(total, totalPages, start, shown) {
    el.pageSize.value = String(state.pageSize);
    el.pageInfo.textContent = '当前 ' + (start + 1) + '–' + (start + shown) + ' 条 / 共 ' + total + ' 条';
    el.pagePrev.disabled = state.page <= 1;
    el.pageNext.disabled = state.page >= totalPages;
    el.pageJump.max = String(totalPages);
    if (document.activeElement !== el.pageJump) el.pageJump.value = String(state.page);

    el.pageNums.innerHTML = pageList(state.page, totalPages).map(function (n) {
      if (n === '...') return '<span class="b-page-ellipsis">…</span>';
      return '<button class="b-page-btn' + (n === state.page ? ' active' : '') + '" type="button" data-page="' + n + '">' + n + '</button>';
    }).join('');
  }

  function goPage(page) {
    var totalPages = Math.max(1, Math.ceil(state.rows.length / state.pageSize));
    var p = Math.min(totalPages, Math.max(1, Number(page) || 1));
    state.page = p;
    renderEntry();
  }

  function onEntryInput(e) {
    var inp = e.target.closest('[data-field]');
    if (!inp) return;
    var id = inp.getAttribute('data-id');
    var row = state.rows.filter(function (r) { return r.id === id; })[0];
    if (!row) return;
    row[inp.getAttribute('data-field')] = inp.value;
    markStale();
    saveSoon();
  }

  function addRow() {
    var last = state.rows[state.rows.length - 1];
    state.rows.push({
      id: uid(),
      section: last ? last.section : '',
      packageName: last ? last.packageName : '',
      bidder: '',
      price: ''
    });
    state.page = Math.max(1, Math.ceil(state.rows.length / state.pageSize));
    renderEntry();
    markStale();
    saveSoon();
    var inputs = el.entryBody.querySelectorAll('[data-field="bidder"]');
    if (inputs.length) inputs[inputs.length - 1].focus();
  }

  function deleteRow(id) {
    state.rows = state.rows.filter(function (r) { return r.id !== id; });
    state.rowsByMethod[state.params.method] = state.rows;
    renderEntry();
    markStale();
    saveSoon();
  }

  function clearAll() {
    if (!state.rows.length) return;
    if (!confirm('确定清空当前 ' + state.rows.length + ' 行投标数据？')) return;
    state.rows = [];
    state.rowsByMethod[state.params.method] = state.rows;
    state.result = null;
    state.stale = false;
    state.marks = {};
    state.expanded = {};
    state.page = 1;
    el.resultsCard.hidden = true;
    el.importStatus.textContent = '';
    el.calcBtn.textContent = '开始计算';
    renderEntry();
    saveSoon();
    toast('已清空');
  }

  /* ------------------------- 导入 ------------------------- */

  async function handleFile(file) {
    if (!file) return;
    // 软提示：本地不限行数，但超大文件仍可能拖慢/卡死浏览器；不直接拒绝，只让用户确认
    if (file.size > 150 * 1024 * 1024 &&
      !confirm('「' + file.name + '」约 ' + (file.size / 1048576).toFixed(1) + ' MB，解析可能较慢并占用大量内存，是否继续？')) {
      el.fileInput.value = '';
      return;
    }
    try {
      var parsed = await parseFile(file);
      if (!parsed.rows.length) throw new Error('未识别到有效数据，请确认包含：分标、分包、投标人、' + (isRate() ? '折扣率' : '投标价格'));
      if (state.rows.length && !confirm('导入将覆盖当前 ' + state.rows.length + ' 行数据，继续？')) return;

      state.rows = parsed.rows;
      sortRowsByGroup();
      state.rowsByMethod[state.params.method] = state.rows;
      state.result = null;
      state.stale = false;
      state.marks = {};
      state.expanded = {};
      state.page = 1;
      if (parsed.projectName) {
        state.projectName = parsed.projectName;
        $('pProject').value = parsed.projectName;
      }
      el.resultsCard.hidden = true;
      var skipText = '';
      if (parsed.skipped) {
        skipText = ' · 跳过 ' + parsed.skipped + ' 行';
        var reasons = [];
        if (parsed.invalidPrice) reasons.push('报价无效 ' + parsed.invalidPrice);
        if (parsed.invalidBidder) reasons.push('投标人为空 ' + parsed.invalidBidder);
        if (reasons.length) skipText += '（' + reasons.join('，') + '）';
      }
      el.importStatus.textContent = '已导入 ' + parsed.rows.length + ' 行 · ' + parsed.info +
        skipText;
      el.calcBtn.textContent = '开始计算';
      renderEntry();
      refreshBidderList();
      saveSoon();
      toast('导入成功：' + parsed.rows.length + ' 行');
    } catch (err) {
      console.error(err);
      toast(err.message || '导入失败', true);
    } finally {
      el.fileInput.value = '';
    }
  }

  var importFileName = '';

  async function parseFile(file) {
    importFileName = file.name;
    var name = file.name.toLowerCase();
    if (/\.(xlsx|xls)$/.test(name)) {
      var buf = await file.arrayBuffer();
      var wb = /\.xls$/.test(name) ? await X.readXlsWorkbook(buf) : await X.readWorkbook(buf);
      var all = [];
      var skipped = 0;
      var invalidPrice = 0;
      var invalidBidder = 0;
      var names = [];
      var valueSuffix = '';
      var priceHeader = '';
      wb.sheets.forEach(function (sheet) {
        var ex = extractRows(sheet.rows || [], sheet.pct || null);
        if (ex.rows.length) {
          all = all.concat(ex.rows);
          skipped += ex.skipped;
          invalidPrice += ex.invalidPrice || 0;
          invalidBidder += ex.invalidBidder || 0;
          names.push(sheet.name);
          if (ex.valueNote) valueSuffix = ex.valueNote;
          else if (!valueSuffix && ex.valueFrom) valueSuffix = '（数值取自「' + ex.valueFrom + '」列）';
          if (!priceHeader && ex.priceHeader) priceHeader = ex.priceHeader;
        }
      });
      if (!all.length) {
        if (skipped) {
          throw new Error('未识别到有效报价：跳过 ' + skipped + ' 行（报价无效 ' + invalidPrice +
            '，投标人为空 ' + invalidBidder + '），请检查报价列表头与数值格式');
        }
        throw new Error('未识别到有效数据，请确认包含：分标、分包、投标人、' + (isRate() ? '折扣率' : '投标价格'));
      }
      if (MAX_ROWS && all.length > MAX_ROWS) throw new Error('单次最多导入 ' + MAX_ROWS + ' 行');
      return {
        rows: all,
        skipped: skipped,
        invalidPrice: invalidPrice,
        invalidBidder: invalidBidder,
        projectName: detectProjectName(wb.sheets),
        info: (names.length > 1
          ? names.length + ' 个工作表（' + names.join('、') + '）'
          : '工作表「' + (names[0] || '') + '」') + valueSuffix +
          (priceHeader ? ' · 报价列「' + priceHeader + '」' : '')
      };
    }
    if (/\.(mhtml|mht|html?)$/.test(name)) {
      var tableRows = X.readTableFile(await file.arrayBuffer(), name);
      if (!tableRows || tableRows.length < 2) throw new Error('网页里没有找到开标记录表格');
      var exHtml = extractRows(tableRows);
      if (!exHtml.rows.length) throw new Error('网页表格里没识别到投标人/价格，请确认保存的是开标记录页');
      return {
        rows: exHtml.rows,
        skipped: exHtml.skipped,
        invalidPrice: exHtml.invalidPrice,
        invalidBidder: exHtml.invalidBidder,
        info: '网页表格（' + (tableRows.length - 1) + ' 行）' +
          (exHtml.valueNote || (exHtml.valueFrom ? '（数值取自「' + exHtml.valueFrom + '」列）' : '')) +
          (exHtml.priceHeader ? ' · 报价列「' + exHtml.priceHeader + '」' : ''),
        projectName: ''
      };
    }
    if (/\.(csv|txt)$/.test(name)) {
      var text = decodeText(await file.arrayBuffer());
      var ex2 = extractRows(X.parseDelimited(text));
      return {
        rows: ex2.rows, skipped: ex2.skipped, invalidPrice: ex2.invalidPrice, invalidBidder: ex2.invalidBidder,
        projectName: '',
        info: 'CSV 文本' + (ex2.valueNote || (ex2.valueFrom ? '（数值取自「' + ex2.valueFrom + '」列）' : '')) +
          (ex2.priceHeader ? ' · 报价列「' + ex2.priceHeader + '」' : '')
      };
    }
    throw new Error('仅支持 .xlsx / .xls / .csv / .txt / .mhtml / .html 网页文件');
  }

  function detectProjectName(sheets) {
    for (var i = 0; i < sheets.length; i++) {
      var rows = sheets[i].rows || [];
      for (var r = 0; r < Math.min(10, rows.length); r++) {
        var row = rows[r] || [];
        for (var c = 0; c < row.length; c++) {
          var text = String(row[c] == null ? '' : row[c]).trim();
          if (text.length >= 8 && text.length <= 120 &&
            /(采购|招标)/.test(text) &&
            !/编号|分标|包号|投标人|序号/.test(text)) {
            return text;
          }
        }
      }
    }
    return '';
  }

  function decodeText(buffer) {
    var bytes = new Uint8Array(buffer);
    var text = new TextDecoder('utf-8').decode(bytes);
    if (text.indexOf('\uFFFD') >= 0) {
      try { text = new TextDecoder('gbk').decode(bytes); } catch (err) { /* 保持 UTF-8 结果 */ }
    }
    return text;
  }

  function findHeader(rows) { return P.findHeader(rows, 20); }
  function guessColumns(rows) { return P.guessColumns(rows); }

  function parsePrice(value, opts) { return P.parsePrice(value, opts); }

  function extractRows(rows, pct) {
    var header = findHeader(rows);
    if (header.index < 0) header = guessColumns(rows);
    var map;
    var start;
    if (header.index >= 0 && header.map && header.map.bidder !== undefined && header.map.price !== undefined) {
      map = header.map;
      start = header.index + 1;
    } else {
      map = { section: 0, packageName: 1, bidder: 2, price: 3 };
      start = 0;
    }
    var headerRow = header.index >= 0 ? (rows[header.index] || []) : [];
    var wantRate = isRate();
    var yuanMethod = isYuan();
    function priceOptsFor(col, rowIndex) {
      return {
        isDiscount: wantRate,
        isYuan: yuanMethod,
        unit: P.headerUnit(headerRow[col]),
        percent: !!(pct && pct[rowIndex] && pct[rowIndex][col])
      };
    }

    // 选「数值列」：折扣率法用「折扣率」，金额法用「投标报价/投标价格」；
    // 若该列为空或全是「/」，自动回退到另一列（如浙江省公司只给折扣率、投标价格填 /）
    function countNumeric(col) {
      var n = 0;
      for (var k = start; k < rows.length; k++) {
        var v = parsePrice((rows[k] || [])[col], priceOptsFor(col, k));
        if (isFinite(v) && v > 0) n += 1;
      }
      return n;
    }
    var rateCol = map.rate;
    var priceCol = map.price;
    var chosenCol = -1;
    if (wantRate) {
      if (rateCol !== undefined && countNumeric(rateCol) > 0) chosenCol = rateCol;
      else if (priceCol !== undefined && countNumeric(priceCol) > 0) chosenCol = priceCol;
    } else {
      if (priceCol !== undefined && countNumeric(priceCol) > 0) chosenCol = priceCol;
      else if (rateCol !== undefined && countNumeric(rateCol) > 0) chosenCol = rateCol;
    }
    if (chosenCol >= 0) map.price = chosenCol;
    var valueFrom = chosenCol === rateCol ? '折扣率' : (chosenCol === priceCol ? '投标价格' : '');
    var valueNote = '';
    if (chosenCol >= 0) {
      if (!wantRate && chosenCol === rateCol) valueNote = '（投标价格列为空，已按折扣率计算）';
      else if (wantRate && chosenCol === priceCol) valueNote = '（折扣率列为空，已按投标价格计算）';
    }

    var out = [];
    var skipped = 0;
    var invalidPrice = 0;
    var invalidBidder = 0;
    var lastSection = '';
    var lastPkg = '';

    for (var i = start; i < rows.length; i++) {
      var row = rows[i] || [];
      var section = String(row[map.section] == null ? '' : row[map.section]).trim();
      if (!section && map.sectionCode !== undefined) {
        section = String(row[map.sectionCode] == null ? '' : row[map.sectionCode]).trim();
      }
      var pkg = String(row[map.packageName] == null ? '' : row[map.packageName]).trim();
      var bidder = String(row[map.bidder] == null ? '' : row[map.bidder]).trim();
      var priceRaw = row[map.price];

      if (!bidder && (priceRaw == null || priceRaw === '')) continue;
      if (!bidder || /^(投标人|供应商)/.test(bidder)) { skipped += 1; invalidBidder += 1; continue; }
      var price = parsePrice(priceRaw, priceOptsFor(map.price, i));
      if (!isFinite(price) || price <= 0) { skipped += 1; invalidPrice += 1; continue; }

      if (!section && lastSection) section = lastSection;
      if (!pkg && lastPkg) pkg = lastPkg;
      if (!section) section = String(importFileName || '').replace(/\.(xlsx|xlsm|xls)$/i, '').trim();
      if (section) lastSection = section;
      if (pkg) lastPkg = pkg;

      out.push({ id: uid(), section: section, packageName: pkg, bidder: bidder, price: price });
      if (MAX_ROWS && out.length > MAX_ROWS) {
        throw new Error('单次最多导入 ' + MAX_ROWS + ' 行');
      }
    }

    return {
      rows: out, skipped: skipped, invalidPrice: invalidPrice, invalidBidder: invalidBidder,
      valueFrom: valueFrom, valueNote: valueNote,
      priceHeader: headerRow[map.price] != null ? String(headerRow[map.price]).trim() : ''
    };
  }

  /* ------------------------- 计算 ------------------------- */

  function calcNow() {
    if (!state.rows.length) {
      toast('请先导入或录入投标数据', true);
      return;
    }
    var params = readParams();
    if (!(E.baseFactor(params) > 0)) {
      toast('浮动系数导致基准价 ≤ 0，请调整浮动系数后重试', true);
      return;
    }

    el.calcBtn.disabled = true;
    el.calcBtn.textContent = '计算中…';

    setTimeout(function () {
      try {
        var mmCalc = E.methodMeta(params.method);
        // 手工录入的报价仍可能是字符串：在此按当前方法统一解析（元/万元/万、全角数字等）。
        // 导入时已经转成数字的行保持原值，避免折扣率小数被二次放大。
        var rowsForCalc = state.rows.map(function (r) {
          var price = r.price;
          if (typeof price === 'string') {
            price = P.parsePrice(price, { isDiscount: mmCalc.rate, isYuan: mmCalc.unit === '元' });
          }
          return { id: r.id, section: r.section, packageName: r.packageName, bidder: r.bidder, price: price };
        });
        var result = E.analyzeAll(rowsForCalc, params);
        if (!result.packages.length) throw new Error('没有可计算的标包');
        state.result = result;
        state.stale = false;
        state.marks = {};
        state.expanded = {};
        if (result.packages[0]) state.expanded[pkgKey(result.packages[0])] = true;

        renderResults();
        el.resultsCard.hidden = false;
        el.calcBtn.textContent = '重新计算';
        el.staleBanner.hidden = true;
        el.exportAll.disabled = false;
        toast('计算完成：' + result.totals.packages + ' 个标包，' + result.totals.bidders + ' 家投标人');
        var top = el.resultsCard.getBoundingClientRect().top + window.scrollY - 70;
        window.scrollTo({ top: top, behavior: 'smooth' });
      } catch (err) {
        console.error(err);
        toast(err.message || '计算失败', true);
        el.calcBtn.textContent = state.result ? '重新计算' : '开始计算';
      } finally {
        el.calcBtn.disabled = false;
      }
    }, 40);
  }

  function renderResults() {
    var result = state.result;
    if (!result) return;
    var p = result.params;
    var mm = E.methodMeta(p.method);
    var rate = mm.rate;
    var kind = mm.kind;

    el.resultSub.textContent = (state.projectName || '未命名项目') + ' · ' +
      result.totals.packages + ' 个标包 · ' + result.totals.bidders + ' 家投标人';

    var overview = [
      ['评分方法', mm.name, false],
      ['浮动说明', E.describeC(p), true],
      ['分组数量', result.totals.packages + ' 个标包', false],
      ['总投标人', result.totals.bidders + ' 家', false],
      [mm.weightPoints ? '价格权值' : '价格权重', p.weight + (mm.weightPoints ? ' 分' : '%'), false]
    ];
    el.overview.innerHTML = overview.map(function (o) {
      return '<div class="b-metric"><span>' + o[0] + '</span><b class="' + (o[2] ? 'blue' : '') + '">' + esc(o[1]) + '</b></div>';
    }).join('');

    el.currentParams.innerHTML = chipsFor(p).map(function (c) {
      return '<span class="b-chip">' + c[0] + ' <b>' + esc(c[1]) + '</b></span>';
    }).join('');

    el.staleBanner.hidden = !state.stale;
    el.exportAll.disabled = state.stale;

    renderFilterOptions();
    renderPkgList();
  }

  /** 结果区顶部的参数快照 */
  function chipsFor(p) {
    var mm = E.methodMeta(p.method);
    var kind = mm.kind;
    var rate = mm.rate;
    var limit = rate
      ? (p.rateCap > 0 ? fmt(p.rateCap) + '%' : '不限制')
      : (p.cap > 0 ? fmt(p.cap) + ' ' + mm.unit : '不限制');
    var chips = [
      ['报价单位', mm.unit],
      ['最高限值', limit],
      ['异常倍数', (rate ? 100 : p.abnormalFactor) + ' 倍'],
      ['得分精度', p.round2 ? '2 位小数' : '4 位小数']
    ];
    if (kind === 'curve') {
      chips.unshift(['区间 F1/F2', p.f1 + ' / ' + p.f2]);
      chips.splice(2, 0, ['下浮比例 a', p.downA + '%']);
      chips.splice(3, 0, ['曲线指数 n/m', p.powN + ' / ' + p.powM]);
      chips.splice(4, 0, ['价格权重', p.weight + '%']);
    } else if (p.method === 'inner_mongolia') {
      chips.unshift(['区间 X1（含本数）', p.w1 + '% / ' + p.w2 + '%']);
      chips.splice(2, 0, ['浮动系数（抽取）', E.describeC(p)]);
      chips.splice(3, 0, ['扣分 N1/N2', p.n1 + ' / ' + p.n2]);
      chips.splice(4, 0, ['价格权值', p.weight + ' 分']);
    } else {
      chips.unshift([kind === 'composite' ? '区间系数 a/b' : '区间系数 W1/W2', p.w1 + '% / ' + p.w2 + '%']);
      chips.splice(2, 0, ['扣分系数 n1/n2', p.n1 + ' / ' + p.n2]);
      chips.splice(3, 0, ['基准价公式', p.floatDir === 'minus' ? 'A×(1−C)' : 'A×(1+C)']);
      chips.splice(4, 0, ['浮动系数 C', p.cRate + '%']);
      chips.splice(5, 0, ['价格权重', p.weight + '%']);
    }
    return chips;
  }

  /* ------------------------- 筛选 ------------------------- */

  function renderFilterOptions() {
    var result = state.result;
    if (!result) return;
    var sections = [];
    result.packages.forEach(function (p) {
      if (sections.indexOf(p.section) < 0) sections.push(p.section);
    });

    if (state.filters.section && sections.indexOf(state.filters.section) < 0) state.filters.section = '';
    el.filterSection.innerHTML = '<option value="">全部分标</option>' + sections.map(function (s) {
      return '<option value="' + esc(s) + '">' + esc(s) + '</option>';
    }).join('');
    el.filterSection.value = state.filters.section;

    var pkgs = [];
    result.packages.forEach(function (p) {
      if (state.filters.section && p.section !== state.filters.section) return;
      if (pkgs.indexOf(p.packageName) < 0) pkgs.push(p.packageName);
    });
    if (state.filters.packageName && pkgs.indexOf(state.filters.packageName) < 0) state.filters.packageName = '';
    el.filterPackage.innerHTML = '<option value="">全部分包</option>' + pkgs.map(function (s) {
      return '<option value="' + esc(s) + '">' + esc(s) + '</option>';
    }).join('');
    el.filterPackage.value = state.filters.packageName;
  }

  function visiblePackages() {
    var result = state.result;
    if (!result) return [];
    var f = state.filters;
    var q = f.bidder.trim().toLowerCase();
    return result.packages.filter(function (p) {
      if (f.section && p.section !== f.section) return false;
      if (f.packageName && p.packageName !== f.packageName) return false;
      if (q) {
        return p.rows.some(function (r) { return r.bidder.toLowerCase().indexOf(q) >= 0; });
      }
      return true;
    });
  }

  /* ------------------------- 标包列表 ------------------------- */

  function pkgSummaryText(p, mm) {
    var u = mm.unit;
    var rng = '[<b>' + fmt6(p.range.lo) + '</b>, <b>' + fmt6(p.range.hi) + '</b>]' + (mm.rate ? '%' : u);
    if (mm.kind === 'interval') {
      return '初评合格 <b>' + p.validCount + '</b> 家（' + p.bracket + ' 档）'
        + ' · 去极值 <b>' + p.cutHigh + '</b> 高 / <b>' + p.cutLow + '</b> 低'
        + ' · 剩余 <b>' + p.poolCount + '</b> 家'
        + ' · 区间 ' + rng + ' 内 <b>' + p.effectiveCount + '</b> 家'
        + (p.fallback ? ' <span class="warn">（区间内为 0，按规则取剩余全部）</span>' : '');
    }
    if (mm.kind === 'curve') {
      return '有效报价 <b>' + p.validCount + '</b> 家（不按人数去极值）'
        + ' · 有效区间 ' + rng + ' 内 <b>' + p.effectiveCount + '</b> 家'
        + (p.fallback ? ' <span class="warn">（区间内无报价，A2 退化为 A1）</span>' : '');
    }
    if (p.method === 'composite') {
      if (!p.range.used) {
        return '进入详评 <b>' + p.validCount + '</b> 家 · <b>M ≤ 5</b>，直接取全部报价算术平均值';
      }
      return '进入详评 <b>' + p.validCount + '</b> 家（M &gt; 5）'
        + ' · 区间1 ' + rng + ' 内 <b>' + p.effectiveCount + '</b> 家'
        + (p.effectiveCount ? '' : ' <span class="warn">（区间1 内无报价，取全部均值 A3）</span>');
    }
    return '有效报价 <b>' + p.validCount + '</b> 家 · 区间 ' + rng + '（<b>含本数</b>）内 <b>' + p.effectiveCount + '</b> 家';
  }

  function renderPkgList() {
    var pkgs = visiblePackages();
    var total = state.result ? state.result.packages.length : 0;
    var bidderCount = 0;
    pkgs.forEach(function (p) { bidderCount += p.rows.length; });
    el.filterSummary.textContent = '显示 ' + pkgs.length + ' / ' + total + ' 个标包 · ' + bidderCount + ' 家投标人';

    if (!pkgs.length) {
      el.pkgList.innerHTML = '<div class="b-empty"><b>没有匹配的标包</b>请调整筛选条件</div>';
      return;
    }

    var q = state.filters.bidder.trim().toLowerCase();
    var params = state.result.params;
    var mm = E.methodMeta(params.method);
    var rate = mm.rate;
    var showPct = mm.showPercent !== false;
    var priceCol = priceLabel();
    var effLabel = mm.kind === 'interval' ? '有效投标人' : '区间内报价';

    el.pkgList.innerHTML = pkgs.map(function (p) {
      var key = pkgKey(p);
      var open = !!state.expanded[key] || !!q;
      var rows = p.rows.filter(function (r) {
        if (q && r.bidder.toLowerCase().indexOf(q) < 0) return false;
        if (state.onlyWatch && !matchesWatch(r.bidder)) return false;
        return true;
      });
      if (state.onlyWatch && !rows.length) return '';
      var baseText = p.baseOk ? fmt6(p.base) : '—';
      var markedId = state.marks[key];

      var body = '';
      if (open) {
        var summary = pkgSummaryText(p, mm);

        var warnings = (p.warnings || []).map(function (w) {
          return '<span class="warn">' + esc(w.text) + '</span>';
        }).join(' ');

        var tdNum = function (html) { return '<td class="num">' + html + '</td>'; };
        var td = function (html) { return '<td>' + html + '</td>'; };

        var tableRows = rows.map(function (r) {
          var markCell = '—';
          if (r.valid) {
            var marked = markedId === r.id;
            markCell = '<button class="b-mark-btn' + (marked ? ' on' : '') + '" type="button" data-mark="' +
              esc(r.id) + '" data-key="' + encodeURIComponent(key) + '">' + (marked ? '已标记' : '设为中标') + '</button>';
          }

          if (!r.valid || r.rank == null) {
            var bad = [td('—'), td(markCell), td(esc(r.bidder)), tdNum(fmt6(r.price)), tdNum('—'),
              td('<span class="b-tag bad">' + esc(r.reason || '不参与排名') + '</span>')];
            if (showPct) bad.push(tdNum('—'));
            bad.push(tdNum('—'));
            return '<tr class="invalid' + (matchesWatch(r.bidder) ? ' hl' : '') + '">' + bad.join('') + '</tr>';
          }

          var eff = r.effective
            ? '<span class="b-tag ok">是</span>'
            : '<span class="b-tag muted">否</span>';
          var cells = [
            td('<span class="b-rank r' + (r.rank <= 3 ? r.rank : '') + '">' + r.rank + '</span>'),
            td(markCell),
            td(esc(r.bidder)),
            tdNum(fmt6(r.price)),
            '<td class="num b-dev ' + (r.dev > 0 ? 'up' : 'down') + '">' + fmtPct(r.dev * 100) + '</td>',
            td(eff)
          ];
          if (showPct) cells.push(tdNum(fmt(r.priceScore)));
          cells.push('<td class="num b-score">' + fmt(r.finalScore) + '</td>');

          var rowCls2 = [];
          if (r.rank === 1) rowCls2.push('winner');
          if (matchesWatch(r.bidder)) rowCls2.push('hl');
          return '<tr' + (rowCls2.length ? ' class="' + rowCls2.join(' ') + '"' : '') + '>' + cells.join('') + '</tr>';
        }).join('');

        var headCells = ['<th style="width:76px">得分排名</th>', '<th style="width:96px">标记</th>', '<th>投标人名称</th>',
          '<th class="num" style="width:150px">' + priceCol + '</th>', '<th class="num" style="width:92px">偏差率</th>',
          '<th style="width:100px">' + effLabel + '</th>'];
        if (showPct) headCells.push('<th class="num" style="width:124px">价格分(百分制)</th>');
        headCells.push('<th class="num" style="width:110px">' + (mm.weightPoints ? '经济标得分' : '最终得分') + '</th>');

        body = '<div class="b-pkg-body">'
          + '<div class="b-pkg-metrics">'
          + '<div class="b-pkg-metric"><span>基准价(' + (rate ? '%' : mm.unit) + ')</span><b>' + baseText + '</b></div>'
          + '<div class="b-pkg-metric"><span>浮动说明</span><b>' + esc(E.describeC(params)) + '</b></div>'
          + '<div class="b-pkg-metric"><span>' + (mm.kind === 'interval' ? '有效投标人数' : '区间内报价') + '</span><b>' + p.effectiveCount + '</b></div>'
          + '<div class="b-pkg-metric"><span>' + mm.labelA1 + ' / ' + mm.labelA2 + '</span><b>' + fmt6(p.a1) + ' / ' + fmt6(p.a2) + '</b></div>'
          + '</div>'
          + '<div class="b-pkg-summary">' + summary + (warnings ? '<br>' + warnings : '') + '</div>'
          + '<div class="b-result-wrap"><table class="b-result-table">'
          + '<thead><tr>' + headCells.join('') + '</tr></thead>'
          + '<tbody>' + tableRows + '</tbody></table></div></div>';
      }

      return '<article class="b-pkg' + (open ? ' open' : '') + '" data-key="' + encodeURIComponent(key) + '">'
        + '<header class="b-pkg-head" data-toggle="' + encodeURIComponent(key) + '">'
        + '<span class="b-chev">▶</span>'
        + '<div class="b-pkg-title"><b>' + esc(p.section) + '</b><span>' + esc(p.packageName) + '</span></div>'
        + '<div class="b-pkg-meta">'
        + '<span>' + p.count + ' 条 · 有效 <b>' + p.validCount + '</b> 条</span>'
        + '<span>基准价 <b>' + baseText + '</b>' + (rate ? '%' : ' ' + mm.unit) + '</span>'
        + (p.winner ? '<span class="win">第一名 <b>' + esc(p.winner.bidder) + '</b></span>' : '<span>无有效投标人</span>')
        + '</div>'
        + '<div class="b-pkg-actions"><button class="b-btn sm" type="button" data-export="' + encodeURIComponent(key) + '"' + (state.stale ? ' disabled' : '') + '>导出该包</button></div>'
        + '</header>'
        + body
        + '</article>';
    }).join('');
  }

  /* ------------------------- 导出 ------------------------- */

  /** 计算参数的文本描述（导出与规则弹窗共用） */
  function paramText(p) {
    var mm = E.methodMeta(p.method);
    if (mm.kind === 'curve') {
      return 'F1=' + p.f1 + '，F2=' + p.f2 + '，下浮比例 a=' + p.downA + '%，曲线指数 n=' + p.powN + '，m=' + p.powM +
        '，' + (mm.rate ? '最高折扣率=' + p.rateCap + '%，异常倍数=100' : '最高投标价=' + p.cap + ' ' + mm.unit + '，异常倍数=' + p.abnormalFactor) +
        '，权重=' + p.weight + '%';
    }
    if (p.method === 'inner_mongolia') {
      return '区间=' + p.w1 + '%～' + p.w2 + '%（含本数），浮动系数=' + p.imFloat + '%，N1=' + p.n1 + '，N2=' + p.n2 +
        '，最高投标价=' + p.cap + ' 元，价格权值=' + p.weight + ' 分，异常倍数=' + p.abnormalFactor;
    }
    var head = p.method === 'composite'
      ? 'a=' + p.w1 + '%，b=' + p.w2 + '%'
      : 'W1=' + p.w1 + '%，W2=' + p.w2 + '%';
    return head + '，n1=' + p.n1 + '，n2=' + p.n2 + '，C=' + p.cRate + '%' +
      '，基准价公式=' + (p.floatDir === 'minus' ? 'A×(1-C)' : 'A×(1+C)') +
      '，' + (mm.rate ? '最高折扣率=' + p.rateCap + '%，异常倍数=100' : '最高投标价=' + p.cap + ' ' + mm.unit + '，异常倍数=' + p.abnormalFactor) +
      '，权重=' + p.weight + '%';
  }

  function detailRows(pkg) {
    var p = state.result.params;
    var mm = E.methodMeta(p.method);
    var unit = mm.unit;
    var showPct = mm.showPercent !== false;
    var head = ['序号', '分标名称', '投标人名称', mm.rate ? '折扣率(%)' : '投标价格(' + unit + ')', '偏差率(%)', '有效投标人'];
    head.push(showPct ? '价格分(百分制)' : '经济标得分');
    head.push('最终得分', '得分排名', '备注');

    var rows = [
      ['项目名称', state.projectName || '未命名项目'],
      ['开标日期', state.projectDate || ''],
      ['分标名称', pkg.section],
      ['分包名称', pkg.packageName],
      ['评分方法', mm.name],
      ['计算参数', paramText(p)],
      ['浮动说明', E.describeC(p)],
      ['有效投标人数', pkg.validCount],
      ['进入计算家数', pkg.poolCount],
      ['区间内家数', pkg.effectiveCount],
      [mm.labelA1 + '(' + unit + ')', pkg.baseOk ? pkg.a1 : ''],
      [mm.labelA2 + '(' + unit + ')', pkg.baseOk ? pkg.a2 : ''],
      ['基准价(' + unit + ')', pkg.baseOk ? E.round(pkg.base, 6) : ''],
      [],
      head
    ];
    pkg.rows.forEach(function (r, ri) {
      var line = [
        ri + 1,
        pkg.section,
        r.bidder,
        r.price,
        r.dev == null ? '' : E.round(r.dev * 100, 2),
        r.valid ? (r.effective ? '是' : '否') : ''
      ];
      line.push(showPct ? (r.valid ? r.priceScore : '') : (r.valid ? r.finalScore : ''));
      line.push(r.valid ? r.finalScore : '');
      line.push(r.rank == null ? '' : r.rank);
      line.push(r.reason || '');
      if (matchesWatch(r.bidder)) {
        line = line.map(function (v) { return { v: v, fill: 'yellow' }; });
      }
      rows.push(line);
    });
    return rows;
  }

  /* 导出表格的列宽与居中设置（参考用户调整后的版式） */
  var SUM_CENTER = [0, 1, 2, 3, 4, 5, 6, 7, 8];
  var SUM_WIDTHS = { 0: 10, 1: 40, 2: 12, 3: 10, 4: 12, 5: 12, 6: 20, 7: 10, 8: 26 };
  var WATCH_CENTER = [0, 1, 2, 3, 8, 9, 10, 11];
  var WATCH_WIDTHS = { 0: 10, 1: 34, 2: 26, 3: 12, 4: 28, 5: 14, 6: 20, 7: 11, 8: 10, 9: 10, 10: 7, 11: 14 };
  var DETAIL_WIDTHS = { 0: 14, 1: 40, 2: 36, 3: 16, 4: 11, 5: 12, 6: 16, 7: 10, 8: 8, 9: 14 };

  /** 关注厂家明细表（导出用）：顶部带项目信息，表格列与明细表一致 */
  function watchRows(packages) {
    var p = state.result.params;
    var mm = E.methodMeta(p.method);
    var unit = mm.unit;
    var out = [
      ['项目名称', state.projectName || '未命名项目'],
      ['开标日期', state.projectDate || ''],
      ['评分方法', mm.name],
      ['浮动说明', E.describeC(p)],
      ['基准价', P.summarizeBasePrices((packages || []).map(function (pkg) {
        return { base: pkg.base, baseOk: pkg.baseOk, rate: mm.rate };
      }))],
      [mm.weightPoints ? '价格权值' : '价格权重', p.weight + (mm.weightPoints ? ' 分' : '%')],
      ['最高限值', mm.rate ? '最高折扣率 ' + p.rateCap + '%' : '最高投标价 ' + p.cap + ' ' + unit],
      [],
      ['序号', '关注厂家', '分标名称', '分包名称', '投标人名称', '报价(' + unit + ')', '基准价(' + unit + ')',
        '偏差率(%)', '价格分(百分制)', '最终得分', '得分排名', '排名', '有效投标人', '备注']
    ];
    var idx = 0;
    (packages || []).forEach(function (pkg) {
      pkg.rows.forEach(function (r, ri) {
        if (!matchesWatch(r.bidder)) return;
        idx += 1;
        var term = state.watch.filter(function (w) {
          return normName(r.bidder).indexOf(normName(w)) >= 0;
        })[0] || r.bidder;
        var linePrice = (mm.rate && r.price != null && r.price !== '') ? String(r.price) + '%' : r.price;
        var lineBase = pkg.baseOk ? E.round(pkg.base, 6) + (mm.rate ? '%' : '') : '';
        var line = [
          idx, term, pkg.section, pkg.packageName, r.bidder,
          linePrice, lineBase,
          r.dev == null ? '' : E.round(r.dev * 100, 2),
          r.valid ? r.priceScore : '',
          r.valid ? r.finalScore : '',
          r.rank == null ? '' : r.rank,
          ri + 1,
          pkg.validCount,
          r.reason || ''
        ];
        out.push(line.map(function (v) { return { v: v, fill: 'yellow' }; }));
      });
    });
    return out;
  }

  /** 在二维数组中找表头所在行（首列等于指定文字），找不到返回 0 */
  function findHeaderRow(rows, firstCell) {
    for (var i = 0; i < rows.length; i++) {
      if (String((rows[i] || [])[0] || '') === firstCell) return i;
    }
    return 0;
  }

  function exportPackage(pkg) {
    if (state.stale) {
      toast('数据已变更，请重新计算后再导出', true);
      return;
    }
    try {
      var detailOne = detailRows(pkg);
      var sheetsOne = [{ name: '评标结果', rows: detailOne, headerRow: findHeaderRow(detailOne, '序号'),
        freeze: 0, excelTable: true, centerCols: [0, 1, 5, 6, 7, 8], rowHeight: 20 }];
      var watchOne = watchRows([pkg]);
      if (watchOne.length > 1) sheetsOne.push({ name: '关注厂家', rows: watchOne, headerRow: findHeaderRow(watchOne, '序号'), centerCols: WATCH_CENTER, rowHeight: 20 });
      var bytes = X.writeWorkbook(sheetsOne);
      downloadBlob(bytes, safeName(pkg.section) + '_' + safeName(pkg.packageName) + '_' +
        safeName(state.projectName || '未命名项目').slice(0, 24) + '_' + stamp() + '.xlsx');
      toast('已导出：' + pkg.packageName);
    } catch (err) {
      console.error(err);
      toast('导出失败：' + err.message, true);
    }
  }

  function exportSheetName(p) {
    var section = p.section || '未分标';
    var pkg = p.packageName || '未分包';
    var suffix = '-' + pkg;
    if (suffix.length >= 31) return (section + suffix).slice(0, 31);
    var room = 31 - suffix.length;
    return (section.length > room ? section.slice(0, Math.max(1, room)) : section) + suffix;
  }

  /** 工作表名去重 */
  function uniqueSheetName(name, used) {
    var base = String(name || 'Sheet').slice(0, 31);
    var n = base, i = 2;
    while (used[n]) {
      var tail = '_' + i;
      n = base.slice(0, 31 - tail.length) + tail;
      i += 1;
    }
    used[n] = 1;
    return n;
  }

  /** 在表格首行加「返回包汇总」链接 */
  function withBackLink(sheet) {
    var rows = sheet.rows || [];
    var hr = sheet.headerRow;
    var out = [['🔙 返回包汇总']].concat(rows);
    sheet.rows = out;
    if (typeof hr === 'number' && hr >= 0) sheet.headerRow = hr + 1;
    sheet.hyperlinks = (sheet.hyperlinks || []).concat([
      { ref: 'A1', location: "'包汇总'!A1", display: '🔙 返回包汇总' }
    ]);
    return sheet;
  }

  function exportAllPackages() {
    if (!state.result || state.stale) {
      toast('请先完成计算并确保数据未变更', true);
      return;
    }
    try {
      var result = state.result;
      var mm = E.methodMeta(result.params.method);
      var rate = mm.rate;
      var unit = mm.unit;
      var summary = [
        ['项目名称', state.projectName || '未命名项目'],
        ['开标日期', state.projectDate || ''],
        ['评分方法', mm.name],
        ['浮动说明', E.describeC(result.params)],
        [mm.weightPoints ? '价格权值' : '价格权重', result.params.weight + (mm.weightPoints ? ' 分' : '%')],
        ['最高限值', rate ? '最高折扣率 ' + result.params.rateCap + '%' : '最高投标价 ' + result.params.cap + ' ' + unit],
        [],
        ['序号', '分标名称', '分包名称', '投标人数', '有效投标人', '基准价样本', '基准价(' + unit + ')', '最高得分', '第一名']
      ];
      result.packages.forEach(function (p, i) {
        var winName = p.winner ? p.winner.bidder : '';
        summary.push([
          i + 1, p.section, p.packageName, p.count, p.validCount, p.effectiveCount,
          p.baseOk ? E.round(p.base, 6) + (rate ? '%' : '') : '', p.winner ? p.winner.finalScore : '',
          matchesWatch(winName) ? { v: winName, fill: 'yellow' } : winName
        ]);
      });

      // 先定表名（去重），包汇总里按分包名称链接到对应明细表
      var used = { '包汇总': 1, '关注厂家': 1 };
      var names = result.packages.map(function (p) { return uniqueSheetName(exportSheetName(p), used); });
      var summaryLinks = [];
      result.packages.forEach(function (p, i) {
        summaryLinks.push({ ref: 'C' + (summary.length - result.packages.length + i + 1), location: "'" + names[i] + "'!A1" });
      });

      var sheets = [{ name: '包汇总', rows: summary, headerRow: findHeaderRow(summary, '序号'), centerCols: SUM_CENTER, rowHeight: 20, hyperlinks: summaryLinks }];

      // 关注厂家两张表紧跟在包汇总后面，方便打印
      var watchAll = watchRows(result.packages);
      if (watchAll.length > 1) sheets.push(withBackLink({ name: '关注厂家', rows: watchAll, headerRow: findHeaderRow(watchAll, '序号'), centerCols: WATCH_CENTER, rowHeight: 20 }));

      result.packages.forEach(function (p, i) {
        var rows = detailRows(p);
        sheets.push(withBackLink({
          name: names[i],
          rows: rows,
          headerRow: findHeaderRow(rows, '序号'),
          freeze: 0, excelTable: true, centerCols: [0, 1, 5, 6, 7, 8], rowHeight: 20
        }));
      });

      var bytes = X.writeWorkbook(sheets);
      var secs = [];
      result.packages.forEach(function (p) { if (secs.indexOf(p.section) < 0) secs.push(p.section); });
      var namePart = secs.length === 1 ? safeName(secs[0]) : '全部标包';
      downloadBlob(bytes, namePart + '_' + safeName(state.projectName || '未命名项目').slice(0, 30) + '_' + stamp() + '.xlsx');
      toast('已导出全部 ' + result.packages.length + ' 个标包');
    } catch (err) {
      console.error(err);
      toast('导出失败：' + err.message, true);
    }
  }

  function downloadTemplate() {
    try {
      var mm = meta();
      var priceHead = mm.rate ? '折扣率(%)' : '投标价格(' + mm.unit + ')';
      var sample = mm.rate ? [0.75, 0.85, 0.7] : (mm.unit === '元' ? [10800000, 10955000, 5600000] : [1080, 1095.5, 560]);
      var rows = [
        ['分标名称', '分包名称', '投标人名称', priceHead],
        ['锥形水泥杆-非预应力', '包1', '示例投标人A', sample[0]],
        ['锥形水泥杆-非预应力', '包1', '示例投标人B', sample[1]],
        ['架空绝缘导线', '包2', '示例投标人C', sample[2]]
      ];
      var bytes = X.writeWorkbook([{ name: '开标记录', rows: rows }]);
      downloadBlob(bytes, (mm.rate ? '折扣率' : '开标记录') + '导入模板.xlsx');
      toast('模板已下载（报价单位：' + mm.unit + '）');
    } catch (err) {
      toast('模板生成失败：' + err.message, true);
    }
  }

  /* ------------------------- 状态 / 持久化 ------------------------- */

  function markStale() {
    saveSoon();
    if (!state.result) return;
    state.stale = true;
    el.staleBanner.hidden = false;
    el.exportAll.disabled = true;
    el.pkgList.querySelectorAll('[data-export]').forEach(function (b) { b.disabled = true; });
  }

  function saveSoon() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveState, 600);
  }

  function saveState() {
    try {
      localStorage.setItem(LS_KEY, JSON.stringify({
        version: 1,
        savedAt: new Date().toISOString(),
        params: state.params,
        projectName: state.projectName,
        projectDate: state.projectDate
      }));
    } catch (err) { /* 隐私模式忽略 */ }
  }

  function loadState() {
    try {
      var raw = localStorage.getItem(LS_KEY);
      if (!raw) return null;
      var data = JSON.parse(raw);
      if (!data || data.version !== 1 || !data.params) return null;
      return data;
    } catch (err) {
      return null;
    }
  }

  /* ------------------------- 规则 / 对话框 ------------------------- */

  var RULE_BLOCK = {
    interval_amount: 'rulesAmount',
    interval_rate: 'rulesRate',
    curve_amount: 'rulesCurve',
    curve_rate: 'rulesCurve',
    composite: 'rulesComposite',
    inner_mongolia: 'rulesMongolia'
  };
  var RULE_CHIPS = {
    interval_amount: 'ruleParamsAmount',
    interval_rate: 'ruleParamsRate',
    curve_amount: 'ruleParamsCurve',
    curve_rate: 'ruleParamsCurve',
    composite: 'ruleParamsComposite',
    inner_mongolia: 'ruleParamsMongolia'
  };

  function openRules() {
    readParams();
    var p = state.params;
    var mm = meta();
    el.rulesTitle.textContent = '计算规则 · ' + mm.name;

    var target = RULE_BLOCK[p.method];
    ['rulesAmount', 'rulesRate', 'rulesCurve', 'rulesComposite', 'rulesMongolia'].forEach(function (id) {
      $(id).hidden = id !== target;
    });

    if (target === 'rulesCurve') {
      $('curveUnitBadge').textContent = '报价单位：' + (mm.rate ? '折扣率（%）' : mm.unit);
      $('curveRateNote').hidden = !mm.rate;
    }

    var chipBox = $(RULE_CHIPS[p.method]);
    if (chipBox) {
      chipBox.innerHTML = chipsFor(p).map(function (c) {
        return '<span>' + esc(c[0] + '：' + c[1]) + '</span>';
      }).join('');
    }

    if (typeof el.rulesDialog.showModal === 'function') el.rulesDialog.showModal();
    else el.rulesDialog.setAttribute('open', 'open');
  }

  function closeRules() {
    if (typeof el.rulesDialog.close === 'function') el.rulesDialog.close();
    else el.rulesDialog.removeAttribute('open');
  }

  /* ------------------------- 事件 ------------------------- */

  function bindEvents() {
    ['pProject', 'pDate', 'pW1', 'pW2', 'pF1', 'pF2', 'pDownA', 'pPowN', 'pPowM', 'pImFloat',
      'pN1', 'pN2', 'pC', 'pDir', 'pCap', 'pWeight', 'pAbnormal', 'pRound'].forEach(function (id) {
      var node = $(id);
      node.addEventListener('input', onParamChange);
      node.addEventListener('change', onParamChange);
    });

    el.entryBody.addEventListener('input', onEntryInput);
    el.entryBody.addEventListener('click', function (e) {
      var btn = e.target.closest('[data-del]');
      if (!btn) return;
      deleteRow(btn.getAttribute('data-del'));
    });

    $('addRowBtn').addEventListener('click', addRow);
    $('clearBtn').addEventListener('click', clearAll);
    $('calcBtn').addEventListener('click', calcNow);

    el.pageSize.addEventListener('change', function () {
      state.pageSize = Number(el.pageSize.value) || 50;
      state.page = 1;
      renderEntry();
    });
    el.pagePrev.addEventListener('click', function () { goPage(state.page - 1); });
    el.pageNext.addEventListener('click', function () { goPage(state.page + 1); });
    el.pageNums.addEventListener('click', function (e) {
      var btn = e.target.closest('[data-page]');
      if (btn) goPage(btn.getAttribute('data-page'));
    });
    function onJump() {
      if (el.pageJump.value === '') return;
      goPage(el.pageJump.value);
      el.pageJump.blur();
    }
    el.pageJump.addEventListener('keydown', function (e) {
      if (e.key === 'Enter') {
        e.preventDefault();
        onJump();
      }
    });
    el.pageJump.addEventListener('change', onJump);

    $('importBtn').addEventListener('click', function () { el.fileInput.click(); });
    el.fileInput.addEventListener('change', function () { handleFile(el.fileInput.files[0]); });
    $('downloadTemplate').addEventListener('click', downloadTemplate);

    el.filterSection.addEventListener('change', function () {
      state.filters.section = el.filterSection.value;
      state.filters.packageName = '';
      renderFilterOptions();
      renderPkgList();
    });
    el.filterPackage.addEventListener('change', function () {
      state.filters.packageName = el.filterPackage.value;
      renderPkgList();
    });
    el.filterBidder.addEventListener('input', function () {
      clearTimeout(filterTimer);
      filterTimer = setTimeout(function () {
        state.filters.bidder = el.filterBidder.value;
        renderPkgList();
      }, 160);
    });
    $('clearFilters').addEventListener('click', function () {
      state.filters = { section: '', packageName: '', bidder: '' };
      el.filterBidder.value = '';
      renderFilterOptions();
      renderPkgList();
    });

    $('expandAll').addEventListener('click', function () {
      state.result.packages.forEach(function (p) { state.expanded[pkgKey(p)] = true; });
      renderPkgList();
    });
    $('collapseAll').addEventListener('click', function () {
      state.expanded = {};
      renderPkgList();
    });

    el.pkgList.addEventListener('click', function (e) {
      var markBtn = e.target.closest('[data-mark]');
      if (markBtn) {
        e.stopPropagation();
        var mKey = decodeURIComponent(markBtn.getAttribute('data-key'));
        var mId = markBtn.getAttribute('data-mark');
        if (state.marks[mKey] === mId) delete state.marks[mKey];
        else state.marks[mKey] = mId;
        renderPkgList();
        return;
      }
      var exportBtn = e.target.closest('[data-export]');
      if (exportBtn) {
        e.stopPropagation();
        var pkg = state.result.packages.filter(function (p) {
          return encodeURIComponent(pkgKey(p)) === exportBtn.getAttribute('data-export');
        })[0];
        if (pkg) exportPackage(pkg);
        return;
      }
      var head = e.target.closest('[data-toggle]');
      if (!head) return;
      var key = decodeURIComponent(head.getAttribute('data-toggle'));
      state.expanded[key] = !state.expanded[key];
      renderPkgList();
    });

    $('exportAll').addEventListener('click', exportAllPackages);

    $('openRules').addEventListener('click', openRules);
    $('saveParams').addEventListener('click', saveParamPreset);
    $('loadParams').addEventListener('click', loadParamPreset);
    $('openRules2').addEventListener('click', openRules);
    $('closeRules').addEventListener('click', closeRules);
    $('rulesOk').addEventListener('click', closeRules);
    el.rulesDialog.addEventListener('click', function (e) {
      if (e.target === el.rulesDialog) closeRules();
    });

    document.getElementById('methodRow').addEventListener('click', function (e) {
      var card = e.target.closest('[data-method]');
      if (!card) return;
      var method = card.getAttribute('data-method');
      if (method === state.params.method) return;
      switchMethod(method);
    });

    el.entryWrap.addEventListener('dragover', function (e) {
      e.preventDefault();
    });
    el.entryWrap.addEventListener('drop', function (e) {
      e.preventDefault();
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFile(e.dataTransfer.files[0]);
      }
    });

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
      renderEntry();
      if (state.result) renderPkgList();
      toast('已清空关注厂家');
    });
    $('onlyWatch').addEventListener('change', function () {
      state.onlyWatch = $('onlyWatch').checked;
      saveWatch();
      renderEntry();
      if (state.result) renderPkgList();
    });
    $('watchChips').addEventListener('click', function (e) {
      var btn = e.target.closest('[data-unwatch]');
      if (btn) removeWatchName(btn.getAttribute('data-unwatch'));
    });

    window.addEventListener('beforeunload', saveState);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();
