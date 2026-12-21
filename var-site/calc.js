/* calc.js — 所有核心計算都在這個檔案，與 Excel「驗算」工作表逐列對應。
 * 要改公式 / 假設，只需要改這裡（對照 Excel 驗算!B16:B25）。 */
(function (root) {
  'use strict';

  var TRADING_DAYS = 252; // 假設：一年 252 個交易日（Excel 驗算!B21 的 SQRT(252)）

  // 標準常態 CDF：用 erf 的泰勒級數（|x| 小）+ 連分數（尾端），精度約 1e-14
  function erf(x) {
    var ax = Math.abs(x), s;
    if (ax < 3) {
      var sum = 0, term = ax; // term_n = ax^(2n+1)/n! 的交錯級數
      for (var n = 0; n < 80; n++) {
        sum += term / (2 * n + 1);
        term = -term * ax * ax / (n + 1);
      }
      s = 2 / Math.sqrt(Math.PI) * sum;
    } else {
      // erfc 連分數
      var f = 0;
      for (var k = 60; k >= 1; k--) f = k / 2 / (ax + f);
      s = 1 - Math.exp(-ax * ax) / Math.sqrt(Math.PI) / (ax + f);
    }
    return x < 0 ? -s : s;
  }
  function normCdf(x) { return 0.5 * (1 + erf(x / Math.SQRT2)); }
  function normPdf(x) { return Math.exp(-0.5 * x * x) / Math.sqrt(2 * Math.PI); }

  // NORM.S.INV：Acklam 近似 + 兩次牛頓修正 → 與 Excel 吻合到 1e-12 以上
  function normInv(p) {
    if (!(p > 0 && p < 1)) return NaN;
    var a = [-3.969683028665376e+01, 2.209460984245205e+02, -2.759285104469687e+02, 1.383577518672690e+02, -3.066479806614716e+01, 2.506628277459239e+00];
    var b = [-5.447609879822406e+01, 1.615858368580409e+02, -1.556989798598866e+02, 6.680131188771972e+01, -1.328068155288572e+01];
    var c = [-7.784894002430293e-03, -3.223964580411365e-01, -2.400758277161838e+00, -2.549732539343734e+00, 4.374664141464968e+00, 2.938163982698783e+00];
    var d = [7.784695709041462e-03, 3.224671290700398e-01, 2.445134137142996e+00, 3.754408661907416e+00];
    var pl = 0.02425, x, q, r;
    if (p < pl) {
      q = Math.sqrt(-2 * Math.log(p));
      x = (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
    } else if (p <= 1 - pl) {
      q = p - 0.5; r = q * q;
      x = (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1);
    } else {
      q = Math.sqrt(-2 * Math.log(1 - p));
      x = -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1);
    }
    for (var i = 0; i < 2; i++) {
      var e = normCdf(x) - p;
      x = x - e / normPdf(x);
    }
    return x;
  }

  // 組合年化標準差（Excel 驗算!B19）
  function portSd(w1, s1, s2, rho) {
    var w2 = 1 - w1;
    return Math.sqrt(w1 * w1 * s1 * s1 + w2 * w2 * s2 * s2 + 2 * w1 * w2 * s1 * s2 * rho);
  }

  /* 輸入 i：
   * V 投資金額, w 股票權重, rs 股票報酬, ss 股票σ, rb 債券報酬, sb 債券σ,
   * rho 相關係數, pi 通膨, rf 無風險利率, cl 信賴水準, T 年數, hd 持有天數 */
  function calc(i) {
    var w2 = 1 - i.w;
    var Rp = i.w * i.rs + w2 * i.rb;                         // B17
    var rReal = (1 + Rp) / (1 + i.pi) - 1;                   // B18 費雪方程式
    var sp = portSd(i.w, i.ss, i.sb, i.rho);                 // B19
    var sharpe = sp > 0 ? (Rp - i.rf) / sp : NaN;            // B20
    var z = normInv(i.cl);                                   // NORM.S.INV
    var sd = sp / Math.sqrt(TRADING_DAYS);                   // 日標準差 = σp/√252
    var VaR = i.V * z * sd;                                  // B21
    var phi = normPdf(z);
    var CVaR = i.V * (phi / (1 - i.cl)) * sd;                // B22
    var VaRn = VaR * Math.sqrt(i.hd);                        // B23
    var sumVaR = i.V * z * ((i.w * i.ss + w2 * i.sb) / Math.sqrt(TRADING_DAYS));
    var divBenefit = sumVaR - VaR;                           // B24
    var fvReal = i.V * Math.pow(1 + rReal, i.T);             // B25
    return {
      w2: w2, Rp: Rp, rReal: rReal, sp: sp, sharpe: sharpe, z: z, sd: sd, phi: phi,
      VaR: VaR, CVaR: CVaR, VaRn: VaRn, sumVaR: sumVaR, divBenefit: divBenefit, fvReal: fvReal,
      fvNominal: i.V * Math.pow(1 + Rp, i.T),
      fvCash: i.V / Math.pow(1 + i.pi, i.T)
    };
  }

  var api = { calc: calc, normInv: normInv, normPdf: normPdf, normCdf: normCdf, portSd: portSd, TRADING_DAYS: TRADING_DAYS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.VarCalc = api;
})(typeof window !== 'undefined' ? window : this);
