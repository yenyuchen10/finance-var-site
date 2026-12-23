/* app.js — 介面、圖表。計算全部來自 calc.js（VarCalc.calc）。 */
(function () {
  'use strict';
  var C = window.VarCalc;
  var $ = function (id) { return document.getElementById(id); };

  // 與 Excel「驗算」工作表 B / C / D 欄相同（百分比欄位以小數儲存）
  var SCEN = [
    { V: 1e6, w: .3, rs: .07, ss: .16, rb: .03, sb: .05, rho: -.2, pi: .015, rf: .015, cl: .95, T: 10, hd: 10 },
    { V: 1e6, w: .6, rs: .08, ss: .18, rb: .035, sb: .06, rho: .1, pi: .025, rf: .017, cl: .95, T: 10, hd: 10 },
    { V: 1e6, w: .8, rs: .09, ss: .24, rb: .04, sb: .08, rho: .4, pi: .05, rf: .02, cl: .99, T: 10, hd: 10 }
  ];
  var PCT = ['w', 'rs', 'ss', 'rb', 'sb', 'pi', 'rf']; // 畫面以 % 輸入
  var active = 1;

  var money = function (x) { return '$' + Math.round(x).toLocaleString('en-US'); };
  var pct = function (x, d) { return (x * 100).toFixed(d == null ? 2 : d) + '%'; };
  var num = function (x, d) { return Number(x).toFixed(d); };

  /* ---------- 滑桿：與數字欄位雙向同步 [最小, 最大, 間距]（單位與欄位相同，百分比欄位為 %） ---------- */
  var SL = {
    V: [100000, 10000000, 10000], w: [0, 100, 1],
    rs: [-10, 20, .1], ss: [0, 50, .1], rb: [-5, 15, .1], sb: [0, 30, .1],
    rho: [-1, 1, .05], pi: [-2, 15, .1], rf: [0, 10, .1], T: [1, 50, 1], hd: [1, 60, 1]
  };
  Object.keys(SL).forEach(function (k) {
    var inp = $(k), r = document.createElement('input');
    r.type = 'range'; r.className = 'slider'; r.id = k + '_sl'; r.dataset.k = k;
    r.min = SL[k][0]; r.max = SL[k][1]; r.step = SL[k][2];
    r.setAttribute('aria-label', inp.parentNode.firstChild.textContent.trim() + '（滑桿）');
    inp.parentNode.appendChild(r);
  });
  function syncSliders() {
    Object.keys(SL).forEach(function (k) { $(k + '_sl').value = $(k).value; });
  }

  function setForm(s) {
    Object.keys(s).forEach(function (k) {
      var el = $(k); if (!el || k === 'cl') return;
      el.value = PCT.indexOf(k) >= 0 ? +(s[k] * 100).toFixed(6) : s[k];
    });
    // select 需要完全相同的字串
    var clEl = $('cl');
    for (var i = 0; i < clEl.options.length; i++) if (Math.abs(+clEl.options[i].value - s.cl) < 1e-9) clEl.selectedIndex = i;
    syncSliders();
  }

  function readForm() {
    var s = {}, bad = [];
    ['V', 'w', 'rs', 'ss', 'rb', 'sb', 'rho', 'pi', 'rf', 'cl', 'T', 'hd'].forEach(function (k) {
      var el = $(k), v = parseFloat(el.value);
      el.classList.remove('bad');
      if (!isFinite(v)) { bad.push(k); el.classList.add('bad'); return; }
      s[k] = PCT.indexOf(k) >= 0 ? v / 100 : v;
    });
    var m = '';
    function chk(cond, k, text) { if (cond) { $(k).classList.add('bad'); if (!m) m = text; } }
    if (bad.length) m = '請填入所有欄位（數字）。';
    else {
      chk(s.V <= 0, 'V', '投資金額必須大於 0。');
      chk(s.w < 0 || s.w > 1, 'w', '股票權重需在 0%～100% 之間（債券權重 = 1 − 股票權重）。');
      chk(s.ss < 0 || s.sb < 0, 'ss', '標準差不可為負。');
      chk(s.rho < -1 || s.rho > 1, 'rho', '相關係數 ρ 需在 −1 到 1 之間。');
      chk(s.pi <= -1, 'pi', '通膨率需大於 −100%。');
      chk(s.T < 1 || s.T > 50 || s.T % 1 !== 0, 'T', '投資年數請填 1～50 的整數。');
      chk(s.hd < 1 || s.hd > 250 || s.hd % 1 !== 0, 'hd', '持有天數請填 1～250 的整數。');
      if (!m && C.portSd(s.w, s.ss, s.sb, s.rho) === 0) m = '組合標準差為 0，VaR 為 0（夏普比率無意義）。';
    }
    $('msg').textContent = m;
    return (bad.length || (m && !/為 0/.test(m))) ? null : s;
  }

  /* ---------- 核心計算卡片 ---------- */
  function cards(s, r) {
    var sdD = r.sd;
    var list = [
      { cls: 'neutral', name: '① 組合年化標準差 σp', xl: 'Excel 驗算!B19', big: pct(r.sp),
        what: '股債合起來，一年的報酬大約會上下波動多少。',
        f: 'σp = √(w₁²σ₁² + w₂²σ₂² + 2w₁w₂σ₁σ₂ρ)',
        sub: '= √(' + num(s.w, 2) + '²×' + num(s.ss, 2) + '² + ' + num(r.w2, 2) + '²×' + num(s.sb, 2) + '² + 2×' + num(s.w, 2) + '×' + num(r.w2, 2) + '×' + num(s.ss, 2) + '×' + num(s.sb, 2) + '×' + num(s.rho, 2) + ') = ' + num(r.sp, 6) },
      { cls: 'risk', name: '② 單日 VaR（' + pct(s.cl, 1).replace('.0', '') + '）', xl: 'Excel 驗算!B21', big: money(r.VaR),
        what: '有 ' + pct(s.cl, 1).replace('.0', '') + ' 的把握，正常的一天虧損不會超過這個金額。',
        f: 'VaR = V × Z × σp ÷ √252',
        sub: '= ' + money(s.V) + ' × ' + num(r.z, 4) + ' × (' + num(r.sp, 4) + ' ÷ √252 = ' + num(sdD, 5) + ') = ' + money(r.VaR) },
      { cls: 'risk', name: '③ 單日 CVaR（期望短缺）', xl: 'Excel 驗算!B22', big: money(r.CVaR),
        what: '萬一真的超過 VaR，那天平均會賠多少（一定比 VaR 大）。',
        f: 'CVaR = V × φ(Z) ÷ (1−α) × σp ÷ √252',
        sub: '= ' + money(s.V) + ' × (' + num(r.phi, 5) + ' ÷ ' + num(1 - s.cl, 3) + ') × ' + num(sdD, 5) + ' = ' + money(r.CVaR) },
      { cls: 'ok', name: '④ 分散風險效益', xl: 'Excel 驗算!B24', big: money(r.divBenefit),
        what: '同時持有股與債，比各自單獨計算 VaR 再相加，少賠的金額。',
        f: '效益 = V×Z×(w₁σ₁+w₂σ₂)÷√252 − 組合 VaR',
        sub: '= ' + money(r.sumVaR) + ' − ' + money(r.VaR) + ' = ' + money(r.divBenefit) },
      { cls: 'neutral', name: '⑤ ' + s.T + ' 年後實質購買力', xl: 'Excel 驗算!B18、B25', big: money(r.fvReal),
        what: '扣掉通膨，相當於今天多少錢（名目報酬 ' + pct(r.Rp) + '，實質報酬 ' + pct(r.rReal) + '）。',
        f: 'r = (1+Rp)/(1+π) − 1；FV = V × (1+r)^T',
        sub: 'Rp = ' + num(s.w, 2) + '×' + num(s.rs, 3) + ' + ' + num(r.w2, 2) + '×' + num(s.rb, 3) + ' = ' + num(r.Rp, 5) + '；r = ' + num(r.rReal, 5) + '；FV = ' + money(s.V) + ' × (1+' + num(r.rReal, 5) + ')^' + s.T + ' = ' + money(r.fvReal) }
    ];
    $('cards').innerHTML = list.map(function (c) {
      return '<article class="card ' + c.cls + '"><div class="top"><span class="name">' + c.name + '</span><span class="xl">' + c.xl + '</span></div>' +
        '<div class="big">' + c.big + '</div><p class="what">' + c.what + '</p>' +
        '<code class="formula">' + c.f + '</code><code class="sub">' + c.sub + '</code></article>';
    }).join('');
    $('aux').innerHTML =
      '<div>組合名目年化報酬 Rp（B17）<b>' + pct(r.Rp) + '</b></div>' +
      '<div>夏普比率（B20）<b>' + (isFinite(r.sharpe) ? num(r.sharpe, 3) : '—') + '</b></div>' +
      '<div>' + s.hd + ' 日持有期 VaR（B23）<b>' + money(r.VaRn) + '</b></div>' +
      '<div>' + s.T + ' 年後名目終值<b>' + money(r.fvNominal) + '</b></div>' +
      '<div>' + s.T + ' 年後純現金實質價值<b>' + money(r.fvCash) + '</b></div>';
  }

  /* ---------- SVG 小工具 ---------- */
  var NS = 'http://www.w3.org/2000/svg';
  function niceTicks(lo, hi, n) {
    var span = hi - lo || 1, step = Math.pow(10, Math.floor(Math.log10(span / n)));
    [1, 2, 2.5, 5, 10].some(function (m) { if (span / (step * m) <= n) { step *= m; return true; } });
    var a = Math.ceil(lo / step) * step, t = [];
    for (var v = a; v <= hi + 1e-9; v += step) t.push(+v.toFixed(10));
    return t;
  }
  function frame(el, W, H, xr, yr, o) {
    var m = { l: 62, r: 14, t: 12, b: 34 };
    var sx = function (x) { return m.l + (x - xr[0]) / (xr[1] - xr[0]) * (W - m.l - m.r); };
    var sy = function (y) { return H - m.b - (y - yr[0]) / (yr[1] - yr[0]) * (H - m.t - m.b); };
    var g = '';
    niceTicks(yr[0], yr[1], 5).forEach(function (t) {
      g += '<line x1="' + m.l + '" x2="' + (W - m.r) + '" y1="' + sy(t) + '" y2="' + sy(t) + '" stroke="var(--grid)"/>' +
        '<text x="' + (m.l - 6) + '" y="' + (sy(t) + 4) + '" text-anchor="end">' + o.yf(t) + '</text>';
    });
    niceTicks(xr[0], xr[1], 6).forEach(function (t) {
      g += '<text x="' + sx(t) + '" y="' + (H - m.b + 16) + '" text-anchor="middle">' + o.xf(t) + '</text>';
    });
    g += '<text x="' + (W - m.r) + '" y="' + (H - 2) + '" text-anchor="end">' + o.xl + '</text>';
    return { sx: sx, sy: sy, g: g, m: m };
  }
  function path(pts, sx, sy) { return pts.map(function (p, i) { return (i ? 'L' : 'M') + sx(p[0]).toFixed(1) + ' ' + sy(p[1]).toFixed(1); }).join(''); }
  function mount(id, W, H, inner, label) {
    $(id).innerHTML = '<svg viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="' + label + '">' + inner + '</svg>';
  }
  function legend(items, x, y) {
    return items.map(function (it, i) {
      return '<rect x="' + (x + i * 150) + '" y="' + (y - 9) + '" width="12" height="3" fill="' + it[1] + '"/><text x="' + (x + i * 150 + 17) + '" y="' + (y - 3) + '">' + it[0] + '</text>';
    }).join('');
  }

  /* 圖 1：單日損益常態分配 + VaR 警戒區（對照 Excel「敏感度與壓力測試」A17:C38） */
  function chartBell(s, r) {
    var W = 520, H = 280, sdAmt = s.V * r.sd, mu = s.V * (r.Rp / C.TRADING_DAYS);
    var pts = [], N = 120;
    for (var i = 0; i <= N; i++) { var x = (-3.5 + 7 * i / N) * sdAmt; pts.push([x, C.normPdf((x - mu) / sdAmt) / sdAmt]); }
    var ymax = Math.max.apply(null, pts.map(function (p) { return p[1]; })) * 1.1;
    var f = frame(null, W, H, [pts[0][0], pts[N][0]], [0, ymax], { xl: '單日損益 ($)', xf: function (v) { return Math.round(v).toLocaleString('en-US'); }, yf: function () { return ''; } });
    var tail = pts.filter(function (p) { return p[0] <= -r.VaR; });
    var s1 = '';
    if (tail.length > 1) {
      var d = path(tail, f.sx, f.sy) + 'L' + f.sx(tail[tail.length - 1][0]) + ' ' + f.sy(0) + 'L' + f.sx(tail[0][0]) + ' ' + f.sy(0) + 'Z';
      s1 = '<path d="' + d + '" fill="var(--risk)" fill-opacity=".35"/>';
    }
    var xv = f.sx(-r.VaR);
    var inner = f.g + s1 + '<path d="' + path(pts, f.sx, f.sy) + '" fill="none" stroke="var(--brand)" stroke-width="2"/>' +
      '<line x1="' + xv + '" x2="' + xv + '" y1="' + f.m.t + '" y2="' + (H - f.m.b) + '" stroke="var(--risk)" stroke-dasharray="4 3"/>' +
      '<text x="' + (xv - 4) + '" y="' + (f.m.t + 12) + '" text-anchor="end" style="fill:var(--risk)">−VaR ' + money(r.VaR) + '</text>';
    mount('ch1', W, H, inner, '單日損益常態分配，紅色為超過 VaR 的區域');
    $('tailPct').textContent = pct(1 - s.cl, 1).replace('.0', '');
  }

  /* 圖 2：ρ 從 −1 到 1 的 VaR（對照 Excel「敏感度與壓力測試」A1:C6） */
  function chartRho(s, r) {
    var W = 520, H = 280, pts = [];
    for (var k = -1; k <= 1.0001; k += 0.05) {
      var o = Object.assign({}, s, { rho: +k.toFixed(2) }); pts.push([+k.toFixed(2), C.calc(o).VaR]);
    }
    var lo = Math.min.apply(null, pts.map(function (p) { return p[1]; })), hi = Math.max.apply(null, pts.map(function (p) { return p[1]; }));
    var pad = (hi - lo) * .12 || hi * .1 || 1;
    var f = frame(null, W, H, [-1, 1], [Math.max(0, lo - pad), hi + pad], { xl: '股債相關係數 ρ', xf: function (v) { return v.toFixed(1); }, yf: function (v) { return Math.round(v).toLocaleString('en-US'); } });
    var inner = f.g + '<path d="' + path(pts, f.sx, f.sy) + '" fill="none" stroke="var(--risk)" stroke-width="2"/>' +
      '<circle cx="' + f.sx(s.rho) + '" cy="' + f.sy(r.VaR) + '" r="5" fill="var(--risk)" stroke="var(--panel)" stroke-width="2"/>' +
      '<text x="' + f.sx(s.rho) + '" y="' + (f.sy(r.VaR) - 10) + '" text-anchor="' + (s.rho > .4 ? 'end' : 'start') + '" style="fill:var(--ink)">ρ=' + num(s.rho, 2) + '：' + money(r.VaR) + '</text>';
    mount('ch2', W, H, inner, '相關係數對單日 VaR 的影響');
  }

  /* 圖 3：現金 / 組合名目 / 組合實質（對照 Excel「經濟情境與通膨」） */
  function chartInfl(s, r) {
    var W = 1040, H = 300, nom = [], real = [], cash = [];
    for (var t = 0; t <= s.T; t++) {
      nom.push([t, s.V * Math.pow(1 + r.Rp, t)]); real.push([t, s.V * Math.pow(1 + r.rReal, t)]); cash.push([t, s.V / Math.pow(1 + s.pi, t)]);
    }
    var all = nom.concat(real, cash).map(function (p) { return p[1]; });
    var lo = Math.min.apply(null, all), hi = Math.max.apply(null, all), pad = (hi - lo) * .08 || 1;
    var f = frame(null, W, H, [0, s.T], [Math.max(0, lo - pad), hi + pad], { xl: '年', xf: function (v) { return v; }, yf: function (v) { return Math.round(v).toLocaleString('en-US'); } });
    function end(p, c, dy) { return '<text x="' + (f.sx(s.T) - 4) + '" y="' + (f.sy(p[1]) + dy) + '" text-anchor="end" style="fill:' + c + '">' + money(p[1]) + '</text>'; }
    var inner = f.g +
      '<path d="' + path(cash, f.sx, f.sy) + '" fill="none" stroke="var(--c-cash)" stroke-width="2" stroke-dasharray="5 4"/>' +
      '<path d="' + path(nom, f.sx, f.sy) + '" fill="none" stroke="var(--c-nom)" stroke-width="2.5"/>' +
      '<path d="' + path(real, f.sx, f.sy) + '" fill="none" stroke="var(--c-real)" stroke-width="2.5"/>' +
      end(nom[s.T], 'var(--c-nom)', -6) + end(real[s.T], 'var(--c-real)', 14) + end(cash[s.T], 'var(--c-cash)', -6) +
      legend([['組合名目價值', 'var(--c-nom)'], ['組合實質購買力', 'var(--c-real)'], ['純現金實質購買力', 'var(--c-cash)']], f.m.l + 8, f.m.t + 8);
    mount('ch3', W, H, inner, '通膨侵蝕下的現金、名目與實質價值');
  }

  /* ---------- 三情境對照表 ---------- */
  var tableRows = null;
  function compareTable() {
    var rs = SCEN.map(function (s) { return { s: s, r: C.calc(s) }; });
    var rows = [
      ['sec', '輸入'],
      ['總投資金額 ($)', function (x) { return money(x.s.V); }],
      ['股票權重', function (x) { return pct(x.s.w, 0); }],
      ['股債相關係數 ρ', function (x) { return num(x.s.rho, 2); }],
      ['預期年通膨率 π', function (x) { return pct(x.s.pi); }],
      ['信賴水準', function (x) { return pct(x.s.cl, 1); }],
      ['sec', '核心計算'],
      ['① 組合年化標準差 σp（B19）', function (x) { return pct(x.r.sp, 4); }],
      ['② 單日 VaR（B21）', function (x) { return money(x.r.VaR); }],
      ['③ 單日 CVaR（B22）', function (x) { return money(x.r.CVaR); }],
      ['④ 分散風險效益（B24）', function (x) { return money(x.r.divBenefit); }],
      ['⑤ ' + SCEN[0].T + ' 年後實質購買力（B25）', function (x) { return money(x.r.fvReal); }],
      ['sec', '輔助指標'],
      ['組合名目年化報酬（B17）', function (x) { return pct(x.r.Rp, 4); }],
      ['實質年化報酬（B18）', function (x) { return pct(x.r.rReal, 4); }],
      ['夏普比率（B20）', function (x) { return num(x.r.sharpe, 4); }],
      ['10 日持有期 VaR（B23）', function (x) { return money(x.r.VaRn); }]
    ];
    var h = '<thead><tr><th>項目</th><th>情境 1 保守</th><th>情境 2 平衡</th><th>情境 3 危機</th></tr></thead><tbody>';
    var tsv = ['項目\t情境1\t情境2\t情境3'];
    rows.forEach(function (row) {
      if (row[0] === 'sec') { h += '<tr class="sec"><td colspan="4">' + row[1] + '</td></tr>'; return; }
      var vals = rs.map(row[1]);
      h += '<tr><td>' + row[0] + '</td>' + vals.map(function (v) { return '<td>' + v + '</td>'; }).join('') + '</tr>';
      tsv.push(row[0] + '\t' + vals.join('\t'));
    });
    $('cmp').innerHTML = h + '</tbody>';
    tableRows = tsv.join('\n');
  }

  /* ---------- 主流程 ---------- */
  function render() {
    var s = readForm();
    if (!s) return;
    var r = C.calc(s);
    cards(s, r); chartBell(s, r); chartRho(s, r); chartInfl(s, r);
  }
  function markTabs(i) {
    active = i;
    [].forEach.call(document.querySelectorAll('.tab'), function (b) { b.setAttribute('aria-selected', String(i >= 0 && +b.dataset.s === i)); });
  }
  [].forEach.call(document.querySelectorAll('.tab'), function (b) {
    b.addEventListener('click', function () { var i = +b.dataset.s; setForm(SCEN[i]); markTabs(i); render(); });
  });
  $('form').addEventListener('input', function (e) {
    var t = e.target;
    if (t.classList.contains('slider')) $(t.dataset.k).value = t.value;      // 拖曳滑桿 → 更新數字欄
    else if (SL[t.id]) $(t.id + '_sl').value = t.value;                      // 輸入數字 → 滑桿跟著動
    markTabs(-1); render();
  });
  $('copyBtn').addEventListener('click', function () {
    var done = function (ok) { $('copyMsg').textContent = ok ? '已複製，可貼到 Excel。' : '無法自動複製，請手動選取表格。'; };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(tableRows).then(function () { done(true); }, function () { done(false); });
    else done(false);
  });

  setForm(SCEN[1]); markTabs(1); compareTable(); render();
})();
