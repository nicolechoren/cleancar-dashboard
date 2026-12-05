/*
 * Financial model: cost of capital, integrated three-statement forecast with an
 * EFN plug, cash flow statement, free cash flow, and short-term asset management.
 * Pure functions of (extracted data, assumptions); no I/O.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Model = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // -------- Public market inputs (no client data here) --------
  // Sources and dates are shown in the app and listed in the README.
  const MARKET_DEFAULTS = {
    rf: 4.96,          // 10-yr U.S. Treasury used by Damodaran's 12/1/2026 implied-ERP update
    mrp: 4.62,         // Damodaran implied ERP, 12/1/2026 (trailing-12-month, adjusted payout)
    sizePremium: 3.0,  // judgment: small, single-site private company (size / illiquidity)
    taxRate: 25.0,     // notional: 21% federal + Idaho 5.3% net of federal benefit (pass-through LLC)
    betaMethod: 'mean',
    weightMethod: 'comps',
    customDebtWeight: 45,
    kdMethod: 'implied', // implied = interest / average debt; ytm = YTM calculator
    ytm: { price: 100, coupon: 9.5, years: 5, face: 100, freq: 2 },
  };
  const COMPS_DEFAULT = [
    { ticker: 'MCW', name: 'Mister Car Wash (taken private 5/19/2026)', beta: 1.29, de: 0.35, tax: 25, use: true,
      src: 'Beta: M1 Finance quote page (last trading beta before delisting). D/E: $3.1B take-private EV less ~$2.29B equity value.' },
    { ticker: 'DRVN', name: 'Driven Brands', beta: 0.91, de: 1.198, tax: 25, use: true,
      src: 'Fox Business quote, 11/27/2026: beta 0.91, total debt / EV 0.545.' },
    { ticker: 'VVV', name: 'Valvoline', beta: 0.94, de: 0.645, tax: 25, use: true,
      src: 'Fox Business quote, 12/4/2026: beta 0.94, total debt / EV 0.392.' },
    { ticker: 'MNRO', name: 'Monro', beta: 1.08, de: 1.079, tax: 25, use: true,
      src: 'Fox Business quote, 11/24/2026: beta 1.08, total debt / EV 0.519.' },
  ];
  // Mister Car Wash FY2025 10-K figures (USD millions) from the course benchmark file (public data).
  // FY2025 cost of revenue is not reported separately; FY2024 cost/revenue ratio (290.71/994.73) is applied.
  const MCW_BENCH = (function () {
    const rev = 1051.73, cogs = 1051.73 * (290.71 / 994.73), ar = 0.64, inv = 5.49, ap = 27.82;
    const dso = ar / rev * 365, dio = inv / cogs * 365, dpo = ap / cogs * 365;
    return { label: 'Mister Car Wash FY2025', dso, dio, dpo, ccc: dso + dio - dpo,
      currentRatio: 59.68 / 184.85, debtToAssets: 0.585, tie: 3.40, ebitdaMarginNote: 'Adj. EBITDA $345.4M on $1,051.7M revenue (32.8%)', adjEbitdaMargin: 345.4 / 1051.73 };
  })();

  const avg = (a, b) => (a + b) / 2;
  const sum = (arr) => arr.reduce((s, x) => s + x, 0);
  const median = (arr) => { const s = [...arr].sort((a, b) => a - b); const m = Math.floor(s.length / 2); return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };

  // ---------- Yield to maturity (bisection on price) ----------
  function ytm({ price, coupon, years, face = 100, freq = 2 }) {
    const n = Math.max(1, Math.round(years * freq)); const c = face * coupon / 100 / freq;
    const pv = (y) => { const r = y / freq; let p = 0; for (let t = 1; t <= n; t++) p += c / Math.pow(1 + r, t); return p + face / Math.pow(1 + r, n); };
    let lo = -0.5, hi = 1.0;
    for (let i = 0; i < 200; i++) { const mid = (lo + hi) / 2; if (pv(mid) > price) lo = mid; else hi = mid; }
    return ((lo + hi) / 2) * 100;
  }

  // ---------- Historical analysis ----------
  function historical(d) {
    const I = d.is.v, B = d.bs.v;
    const h = {};
    for (const k of ['py', 'cy']) {
      const da = I.depreciation[k] + I.siteDep[k];
      const interestRecurring = I.interestTotal[k] - I.lossExtinguish[k];
      const ebit = I.netIncome[k] + I.interestTotal[k] + I.incomeTax[k];
      h[k] = {
        revenue: I.revenue[k], cars: I.carCount[k], passes: I.passes[k],
        fourWall: I.fourWall[k], fourWallMargin: I.revenue[k] ? I.fourWall[k] / I.revenue[k] : 0,
        da, ebit, ebitda: ebit + da, interest: I.interestTotal[k], interestRecurring,
        netIncome: I.netIncome[k],
        revPerCar: I.carCount[k] ? I.revenue[k] / I.carCount[k] : 0,
        laborPerCar: I.carCount[k] ? I.labor[k] / I.carCount[k] : 0,
        chemPerCar: I.carCount[k] ? I.chemicals[k] / I.carCount[k] : 0,
        memberShare: I.revenue[k] ? (I.monthlyUnlimited[k] + I.deferredRevenue[k] * 0) / I.revenue[k] : 0,
        currentRatio: currentLiab(B, k) > 0 ? B.totalCurrentAssets[k] / currentLiab(B, k) : null,
        debtToAssets: B.totalAssets[k] ? B.totalLiabilities[k] / B.totalAssets[k] : 0,
        tie: interestRecurring ? (ebit + I.lossExtinguish[k]) / interestRecurring : null,
        ebitdaCoverage: interestRecurring ? (ebit + da + I.lossExtinguish[k]) / interestRecurring : null,
      };
    }
    // Implied pre-tax cost of debt: recurring interest / average debt
    h.kdImplied = h.cy.interestRecurring / avg(B.debt.py, B.debt.cy) * 100;
    return h;
  }
  function currentLiab(B, k) { return B.ap[k] + B.creditCards[k] + B.accrued[k] + B.deferredRevenue[k]; }

  // ---------- Cost of capital ----------
  function wacc(d, hist, mkt, comps) {
    const T = mkt.taxRate / 100;
    const used = comps.filter((c) => c.use && c.beta > 0);
    const rows = used.map((c) => {
      const t = (c.tax == null ? mkt.taxRate : c.tax) / 100;
      const bu = c.beta / (1 + (1 - t) * c.de);
      return { ...c, bu, dv: c.de / (1 + c.de) };
    });
    const bus = rows.map((r) => r.bu);
    const betaU = bus.length ? (mkt.betaMethod === 'median' ? median(bus) : sum(bus) / bus.length) : 1;
    const compDV = rows.length ? sum(rows.map((r) => r.dv)) / rows.length : 0.4;

    // Site diagnostics for capital structure
    const B = d.bs.v;
    const debt = B.debt.cy;
    const bookEquity = B.totalEquity.cy;
    const evAt10x = hist.cy.ebitda * 10; // CWA: mature car washes ~10-12x EV/EBITDA
    let wd;
    if (mkt.weightMethod === 'custom') wd = mkt.customDebtWeight / 100;
    else if (mkt.weightMethod === 'book') wd = bookEquity > 0 ? debt / (debt + bookEquity) : 0.9;
    else wd = compDV;
    wd = Math.min(Math.max(wd, 0), 0.95);
    const we = 1 - wd;
    const deTarget = wd / we;
    const betaL = betaU * (1 + (1 - T) * deTarget);
    const ke = mkt.rf + betaL * mkt.mrp + mkt.sizePremium;
    const kdPre = mkt.kdMethod === 'ytm' ? ytm(mkt.ytm) : hist.kdImplied;
    const kdAfter = kdPre * (1 - T);
    const w = wd * kdAfter + we * ke;
    return { rows, betaU, betaL, compDV, wd, we, deTarget, ke, kdPre, kdAfter, wacc: w, T,
      keNoSize: mkt.rf + betaL * mkt.mrp, waccNoSize: wd * kdAfter + we * (mkt.rf + betaL * mkt.mrp),
      siteBook: { debt, bookEquity, evAt10x, debtToEV: evAt10x > 0 ? debt / evAt10x : null } };
  }

  // ---------- Default forecast assumptions (derived from the file) ----------
  function defaultAssumptions(d, hist, w) {
    const I = d.is.v, B = d.bs.v, rev = I.revenue.cy;
    const months = d.cars.months || [];
    const cy = months.filter((m) => m.fy === 'CY');
    const pyMonths = months.filter((m) => m.fy === 'PY');
    const partialPY = pyMonths.length < 12 || pyMonths.some((m) => m.siteCars === 0);
    let g1, g1Method;
    const last6 = sum(cy.slice(-6).map((m) => m.siteCars)) * 2;
    if (partialPY && cy.length >= 12 && I.carCount.cy > 0) {
      const gap = last6 / I.carCount.cy - 1;
      g1 = Math.max(0, gap / 2);
      g1Method = `Site was still ramping in the prior year, so year-1 car growth closes half the gap between the last-6-month run rate (${Math.round(last6).toLocaleString()} cars/yr) and this year's ${Math.round(I.carCount.cy).toLocaleString()} cars.`;
    } else if (I.carCount.py > 0) {
      g1 = Math.min(Math.max(I.carCount.cy / I.carCount.py - 1, -0.1), 0.25);
      g1Method = 'Year-1 car growth = this year\'s growth, bounded to −10%…+25%.';
    } else { g1 = 0.05; g1Method = 'Default 5%.'; }
    const depBase = B.buildings.cy + B.equipment.cy;
    const pct = (x) => (rev ? x / rev : 0);
    return {
      years: 3,
      carGrowth: [g1 * 100, 6, 4],
      carGrowthMethod: g1Method,
      runRateCars: last6,
      priceGrowth: 3.0,
      laborPct: pct(I.labor.cy) * 100,
      otherCOGSPct: pct(I.costOfSales.cy - I.labor.cy - I.chemicals.cy) * 100,
      chemPerCar: hist.cy.chemPerCar,
      opexPct: pct(I.opex.cy) * 100,
      gaPct: pct(I.ga.cy - I.siteDep.cy) * 100,
      depRate: depBase ? (hist.cy.da / depBase) * 100 : 5,
      capexPct: 4.0,
      kd: w.kdPre,
      taxRate: 0, // pass-through LLC: no entity-level income tax (FY income tax ≈ $0)
      principal: 0,
      distributions: 0,
      cashPct: pct(B.cash.cy) * 100,
      arPct: pct(B.ar.cy) * 100,
      invPct: pct(B.inventory.cy) * 100,
      prepaidPct: pct(B.prepaid.cy) * 100,
      apPct: pct(B.ap.cy) * 100,
      ccPct: pct(B.creditCards.cy) * 100,
      accruedPct: pct(B.accrued.cy) * 100,
      deferredPct: pct(B.deferredRevenue.cy) * 100,
      plugTo: 'debt', // 'debt' or 'equity'
      // Payables with a debit (negative) balance are held flat rather than grown with sales.
      holdAP: B.ap.cy < 0,
      holdCC: B.creditCards.cy < 0,
    };
  }

  // ---------- Integrated forecast ----------
  function forecast(d, hist, a, w) {
    const I = d.is.v, B = d.bs.v;
    const base = {
      cars: I.carCount.cy, revPerCar: hist.cy.revPerCar, revenue: I.revenue.cy,
      cash: B.cash.cy, ar: B.ar.cy, inventory: B.inventory.cy, prepaid: B.prepaid.cy,
      land: B.land.cy, grossDep: B.buildings.cy + B.equipment.cy, accumDep: B.accumDep.cy,
      rou: B.rou.cy, deposits: B.deposits.cy,
      ap: B.ap.cy, creditCards: B.creditCards.cy, accrued: B.accrued.cy, deferredRevenue: B.deferredRevenue.cy,
      leaseLiab: B.leaseLiab.cy, debt: B.debt.cy, efnCum: 0,
      ownersCapital: B.ownersCapital.cy, retainedEarnings: B.retainedEarnings.cy, homeOffice: B.homeOffice.cy,
    };
    const years = []; let prev = base;
    const T = w.T; // notional tax for NOPAT
    for (let y = 0; y < a.years; y++) {
      const g = (a.carGrowth[y] ?? a.carGrowth[a.carGrowth.length - 1]) / 100;
      const cars = prev.cars * (1 + g);
      const revPerCar = prev.revPerCar * (1 + a.priceGrowth / 100);
      const revenue = cars * revPerCar;
      const labor = revenue * a.laborPct / 100;
      const chemicals = cars * a.chemPerCar * (1 + a.priceGrowth / 100) ** (y + 1);
      const otherCOGS = revenue * a.otherCOGSPct / 100;
      const cogs = labor + chemicals + otherCOGS;
      const grossProfit = revenue - cogs;
      const opex = revenue * a.opexPct / 100;
      const fourWall = grossProfit - opex;
      const ga = revenue * a.gaPct / 100;
      const ebitda = fourWall - ga;
      const capex = revenue * a.capexPct / 100;
      const da = prev.grossDep * a.depRate / 100;
      const ebit = ebitda - da;
      const interest = (prev.debt + (a.plugTo === 'debt' ? prev.efnCum : 0)) * a.kd / 100;
      const ebt = ebit - interest;
      const tax = Math.max(0, ebt) * a.taxRate / 100;
      const netIncome = ebt - tax;

      // Balance sheet before plug
      const s = {
        cars, revPerCar, revenue,
        cash: revenue * a.cashPct / 100, ar: revenue * a.arPct / 100, inventory: revenue * a.invPct / 100, prepaid: revenue * a.prepaidPct / 100,
        land: prev.land, grossDep: prev.grossDep + capex, accumDep: prev.accumDep - da, rou: prev.rou, deposits: prev.deposits,
        ap: a.holdAP ? prev.ap : revenue * a.apPct / 100, creditCards: a.holdCC ? prev.creditCards : revenue * a.ccPct / 100, accrued: revenue * a.accruedPct / 100, deferredRevenue: revenue * a.deferredPct / 100,
        leaseLiab: prev.leaseLiab, debt: Math.max(0, prev.debt - a.principal),
        ownersCapital: prev.ownersCapital, retainedEarnings: prev.retainedEarnings + netIncome - a.distributions, homeOffice: prev.homeOffice,
      };
      const totalCA = s.cash + s.ar + s.inventory + s.prepaid;
      const netPPE = s.land + s.grossDep + s.accumDep;
      const totalAssets = totalCA + netPPE + s.rou + s.deposits;
      const liabBefore = s.ap + s.creditCards + s.accrued + s.deferredRevenue + s.leaseLiab + s.debt;
      const equityBefore = s.ownersCapital + s.retainedEarnings + s.homeOffice;
      const efnCumNeeded = totalAssets - liabBefore - equityBefore; // cumulative plug balance
      s.efnCum = efnCumNeeded;
      const efnYear = efnCumNeeded - prev.efnCum; // new funds needed this year
      const totalLiab = liabBefore + (a.plugTo === 'debt' ? efnCumNeeded : 0);
      const totalEquity = equityBefore + (a.plugTo === 'equity' ? efnCumNeeded : 0);

      // Cash flow statement (indirect)
      const dWC = {
        ar: -(s.ar - prev.ar), inventory: -(s.inventory - prev.inventory), prepaid: -(s.prepaid - prev.prepaid),
        ap: s.ap - prev.ap, creditCards: s.creditCards - prev.creditCards, accrued: s.accrued - prev.accrued, deferredRevenue: s.deferredRevenue - prev.deferredRevenue,
      };
      const cfo = netIncome + da + sum(Object.values(dWC));
      const cfi = -capex + 0; // ROU/deposits held flat
      const cff = (s.debt - prev.debt) - a.distributions + efnYear;
      const netCash = cfo + cfi + cff;

      // Free cash flow (to the firm)
      const nopat = ebit * (1 - T);
      const opCA = totalCA, opCL = s.ap + s.creditCards + s.accrued + s.deferredRevenue;
      const prevNWC = (prev.cash + prev.ar + prev.inventory + prev.prepaid) - (prev.ap + prev.creditCards + prev.accrued + prev.deferredRevenue);
      const nwc = opCA - opCL;
      const fcf = nopat + da - capex - (nwc - prevNWC);

      // Textbook AFN cross-check (year 1 only): AFN = (A*/S0)ΔS − (L*/S0)ΔS − M·S1·(1 − payout)
      years.push({ ...s, labor, chemicals, otherCOGS, cogs, grossProfit, opex, fourWall, ga, ebitda, da, ebit, interest, ebt, tax, netIncome, capex,
        totalCA, netPPE, totalAssets, totalLiab, totalEquity, efnYear, efnCum: efnCumNeeded,
        dWC, cfo, cfi, cff, netCash, cashCheck: netCash - (s.cash - prev.cash),
        nopat, nwc, deltaNWC: nwc - prevNWC, fcf });
      prev = s;
    }
    return { base, years };
  }

  // ---------- Historical cash flow statement and FCF (FY prior → FY current) ----------
  function historicalCashFlow(d, hist, w) {
    const I = d.is.v, B = d.bs.v; const ch = (k) => B[k].cy - B[k].py;
    const ni = I.netIncome.cy, da = hist.cy.da;
    const wc = { ar: -ch('ar'), inventory: -ch('inventory'), prepaid: -ch('prepaid'), ap: ch('ap'), creditCards: ch('creditCards'), accrued: ch('accrued'), deferredRevenue: ch('deferredRevenue') };
    const leaseNet = ch('leaseLiab') - ch('rou');
    const cfo = ni + da + sum(Object.values(wc)) + leaseNet;
    const capex = ch('land') + ch('buildings') + ch('equipment');
    const cfi = -capex - ch('deposits');
    const cff = ch('debt') + ch('ownersCapital') + ch('homeOffice');
    // reconciling item: allocation-driven changes in retained earnings and accumulated depreciation
    const reAdj = ch('retainedEarnings') - ni; // allocation share changes move equity without income
    const adAdj = -(ch('accumDep') + da); // depreciation expense not reflected in allocated accumulated depreciation
    const recon = reAdj + adAdj;
    const net = cfo + cfi + cff + recon;
    const nopat = hist.cy.ebit * (1 - w.T);
    const nwcPY = (B.cash.py + B.ar.py + B.inventory.py + B.prepaid.py) - (B.ap.py + B.creditCards.py + B.accrued.py + B.deferredRevenue.py);
    const nwcCY = (B.cash.cy + B.ar.cy + B.inventory.cy + B.prepaid.cy) - (B.ap.cy + B.creditCards.cy + B.accrued.cy + B.deferredRevenue.cy);
    const fcf = nopat + da - capex - (nwcCY - nwcPY);
    const investedCapital = B.totalAssets.cy - (B.ap.cy + B.creditCards.cy + B.accrued.cy + B.deferredRevenue.cy);
    const roic = investedCapital ? nopat / investedCapital : 0;
    return { ni, da, wc, leaseNet, cfo, capex, cfi, cff, debtChange: ch('debt'), equityChange: ch('ownersCapital') + ch('homeOffice'),
      reAdj, adAdj, recon, net, actualCashChange: ch('cash'), check: net - ch('cash'),
      nopat, nwcPY, nwcCY, deltaNWC: nwcCY - nwcPY, fcf, investedCapital, roic, eva: nopat - investedCapital * w.wacc / 100 };
  }

  // ---------- Short-term asset management ----------
  function workingCapital(d, opts, w) {
    const I = d.is.v, B = d.bs.v;
    const bal = (k, p) => (opts.useAverage && p === 'cy' ? avg(B[k].py, B[k].cy) : B[k][p]);
    const out = {};
    for (const p of ['py', 'cy']) {
      const rev = I.revenue[p], cogs = I.costOfSales[p], mat = I.chemicals[p] + (I.costOfSales[p] - I.labor[p] - I.chemicals[p]);
      const ar = bal('ar', p), inv = bal('inventory', p), ap = bal('ap', p), apAll = ap + bal('creditCards', p);
      const dso = rev ? ar / (rev / 365) : null;
      const dio = cogs ? inv / (cogs / 365) : null;
      const dioMat = mat ? inv / (mat / 365) : null;
      const dpo = cogs ? ap / (cogs / 365) : null;
      out[p] = { rev, cogs, mat, ar, inv, ap, apAll, dso, dio, dioMat, dpo, ccc: dso + dio - dpo,
        dailySales: rev / 365, dailyCogs: cogs / 365 };
    }
    const c = out.cy, b = opts.bench || MCW_BENCH;
    const k = w.wacc / 100;
    const gaps = [
      { item: 'Receivables (DSO)', site: c.dso, bench: b.dso, cash: Math.max(0, (c.dso - b.dso) * c.dailySales) },
      { item: 'Inventory (DIO)', site: c.dio, bench: b.dio, cash: Math.max(0, (c.dio - b.dio) * c.dailyCogs) },
      { item: 'Payables (DPO)', site: c.dpo, bench: b.dpo, cash: Math.max(0, (b.dpo - c.dpo) * c.dailyCogs) },
    ];
    gaps.forEach((g) => { g.annualValue = g.cash * k; });
    return { ...out, bench: b, gaps, totalCash: sum(gaps.map((g) => g.cash)), totalAnnual: sum(gaps.map((g) => g.annualValue)) };
  }

  // Credit-policy change (Brigham & Houston incremental analysis)
  function creditPolicy(p, waccPct) {
    const k = waccPct / 100;
    const s0 = p.sales, s1 = p.sales * (1 + p.salesChange / 100);
    const v = p.vcRatio / 100;
    const ar0 = s0 / 365 * p.dso0, ar1 = s1 / 365 * p.dso1;
    const carry0 = ar0 * v * k, carry1 = ar1 * v * k;
    const bd0 = s0 * p.bad0 / 100, bd1 = s1 * p.bad1 / 100;
    const disc0 = s0 * p.discTake0 / 100 * p.disc0 / 100, disc1 = s1 * p.discTake1 / 100 * p.disc1 / 100;
    const contrib0 = s0 * (1 - v), contrib1 = s1 * (1 - v);
    const profit0 = contrib0 - carry0 - bd0 - disc0, profit1 = contrib1 - carry1 - bd1 - disc1;
    return { s0, s1, ar0, ar1, cashReleased: ar0 - ar1, carry0, carry1, bd0, bd1, disc0, disc1, contrib0, contrib1, profit0, profit1, delta: profit1 - profit0 };
  }

  return { MARKET_DEFAULTS, COMPS_DEFAULT, MCW_BENCH, ytm, historical, wacc, defaultAssumptions, forecast, historicalCashFlow, workingCapital, creditPolicy };
});
