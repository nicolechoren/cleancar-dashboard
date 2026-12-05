/* CleanCar Site Dashboard – UI. All processing happens in this browser tab. */
(function () {
  'use strict';
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  // ---------- formatting ----------
  const fmt$ = (v, d = 0) => (v == null || !isFinite(v) ? 'n/m' : (v < 0 ? '(' : '') + '$' + Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }) + (v < 0 ? ')' : ''));
  const fmtN = (v, d = 0) => (v == null || !isFinite(v) ? 'n/m' : (v < 0 ? '(' : '') + Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }) + (v < 0 ? ')' : ''));
  const fmtP = (v, d = 1) => (v == null || !isFinite(v) ? 'n/m' : (v * 100).toFixed(d) + '%');
  const fmtPct = (v, d = 2) => (v == null || !isFinite(v) ? 'n/m' : v.toFixed(d) + '%');
  const fmtK = (v) => (v == null || !isFinite(v) ? 'n/m' : (Math.abs(v) >= 1e6 ? fmt$(v / 1e6, 2) + 'M' : fmt$(v / 1e3, 1) + 'k'));
  const fmtX = (v, d = 2) => (v == null || !isFinite(v) ? 'n/m' : v.toFixed(d) + 'x');

  // ---------- state ----------
  const S = { data: null, hist: null, mkt: null, comps: null, a: null, w: null, f: null, hc: null, wc: null, wcOpts: { useAverage: false }, bench: null, credit: null, charts: {} };

  // ---------- file loading ----------
  async function loadFile(file) {
    const err = $('#loadError'); err.hidden = true;
    try {
      if (!/\.xlsx$/i.test(file.name)) throw new Error('Please choose an Excel .xlsx file.');
      const buf = await file.arrayBuffer();
      const wb = XlsxReader.read(buf);
      const data = Extract.extract(wb);
      init(data, file.name);
    } catch (e) {
      console.error(e);
      err.textContent = 'Could not read this workbook: ' + e.message;
      err.hidden = false;
      $('#landing').hidden = false; $('#app').hidden = true;
    }
  }
  function wireUpload() {
    for (const id of ['#fileInput', '#fileInput2']) $(id).addEventListener('change', (e) => { if (e.target.files[0]) loadFile(e.target.files[0]); e.target.value = ''; });
    const dz = $('#dropZone');
    ['dragenter', 'dragover'].forEach((ev) => document.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add('over'); }));
    ['dragleave', 'drop'].forEach((ev) => document.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove('over'); }));
    document.addEventListener('drop', (e) => { const f = e.dataTransfer.files[0]; if (f) loadFile(f); });
    $('#printBtn').addEventListener('click', () => window.print());
    $$('.tabs button').forEach((b) => b.addEventListener('click', () => showTab(b.dataset.tab)));
  }
  function showTab(t) {
    $$('.tabs button').forEach((b) => b.classList.toggle('active', b.dataset.tab === t));
    $$('.tab-panel').forEach((p) => { p.hidden = p.id !== 'tab-' + t; });
    window.scrollTo(0, 0);
  }

  function init(data, fileName) {
    S.data = data;
    S.hist = Model.historical(data);
    S.mkt = JSON.parse(JSON.stringify(Model.MARKET_DEFAULTS));
    S.comps = JSON.parse(JSON.stringify(Model.COMPS_DEFAULT));
    S.bench = { ...Model.MCW_BENCH };
    S.w = Model.wacc(data, S.hist, S.mkt, S.comps);
    S.a = Model.defaultAssumptions(data, S.hist, S.w);
    const I = data.is.v, B = data.bs.v;
    const creditSales = I.fleetRevenue.cy + (data.is.lines.find((l) => l.code === '43001')?.cy || 0) * 0;
    S.credit = {
      sales: Math.round(creditSales), dso0: creditSales > 0 ? Math.round(B.ar.cy / creditSales * 365) : 45, dso1: 30,
      salesChange: -2, vcRatio: Math.round((I.costOfSales.cy + I.opex.cy) / I.revenue.cy * 100), bad0: 2, bad1: 1,
      disc0: 0, discTake0: 0, disc1: 0, discTake1: 0,
    };
    $('#siteTitle').textContent = `${data.title} · ${fileName}`;
    $('#landing').hidden = true; $('#app').hidden = false;
    $('#replaceBtn').hidden = false; $('#printBtn').hidden = false;
    renderWarnings();
    buildWaccTab(); buildForecastTab(); buildWcTab(); buildStatementsTab();
    recompute();
    showTab('overview');
  }

  function recompute() {
    const d = S.data;
    S.w = Model.wacc(d, S.hist, S.mkt, S.comps);
    if (S.a.kdLinked !== false) S.a.kd = S.w.kdPre;
    S.f = Model.forecast(d, S.hist, S.a, S.w);
    S.hc = Model.historicalCashFlow(d, S.hist, S.w);
    S.wc = Model.workingCapital(d, { useAverage: S.wcOpts.useAverage, bench: S.bench }, S.w);
    S.cp = Model.creditPolicy(S.credit, S.w.wacc);
    renderOverview(); updateWacc(); updateForecast(); updateWc(); updateStatements(); renderRecs();
  }

  function renderWarnings() {
    const w = S.data.warnings;
    $('#warnings').innerHTML = w.length ? `<div class="callout warn"><strong>Data checks:</strong><ul>${w.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '';
  }

  // ---------- charts ----------
  function chart(id, cfg) {
    if (S.charts[id]) S.charts[id].destroy();
    const el = document.getElementById(id); if (!el) return;
    cfg.options = Object.assign({ responsive: true, maintainAspectRatio: false, animation: false,
      plugins: { legend: { labels: { boxWidth: 12, font: { size: 11 } } } } }, cfg.options || {});
    S.charts[id] = new Chart(el, cfg);
  }
  const C = { s1: '#1f6f9f', s2: '#2a9d8f', s3: '#e9a23b', s4: '#8a6bb8', s5: '#c75c5c', grey: '#9aa7b4' };
  const moneyAxis = { ticks: { callback: (v) => fmtK(v) } };

  // ---------- Overview ----------
  function fyLabel(offset) {
    const m = /(\d{4})\s*$/.exec(S.data.is.cyLabel); const y = m ? +m[1] : new Date().getFullYear();
    return 'FY' + (y + offset);
  }
  function renderOverview() {
    const h = S.hist, I = S.data.is.v, f1 = S.f.years[0], wc = S.wc.cy;
    const chg = (a, b) => (b ? (a - b) / Math.abs(b) : null);
    const kpi = (label, value, delta, cls = '') => `<div class="kpi"><div class="label">${label}</div><div class="value ${cls}">${value}</div><div class="delta">${delta || ''}</div></div>`;
    const months = S.data.cars.months;
    const last6 = months.filter((m) => m.fy === 'CY').slice(-6);
    const runRev = S.a.runRateCars * h.cy.revPerCar;
    $('#tab-overview').innerHTML = `
      <div class="kpis">
        ${kpi('Revenue ' + fyLabel(0), fmtK(h.cy.revenue), `${fmtK(h.py.revenue)} prior year (+${fmtP(chg(h.cy.revenue, h.py.revenue), 0)})`)}
        ${kpi('Cars washed', fmtN(h.cy.cars), `Run rate ${fmtN(S.a.runRateCars)} cars/yr (last 6 mo × 2)`)}
        ${kpi('Revenue per car', fmt$(h.cy.revPerCar, 2), `Prior ${fmt$(h.py.revPerCar, 2)}`)}
        ${kpi('4-Wall margin', fmtP(h.cy.fourWallMargin), `4-Wall income ${fmtK(h.cy.fourWall)}`)}
        ${kpi('EBITDA (after allocated G&A)', fmtK(h.cy.ebitda), `Margin ${fmtP(h.cy.ebitda / h.cy.revenue)}`)}
        ${kpi('Net income', fmtK(h.cy.netIncome), `Interest ${fmtK(h.cy.interest)}`, h.cy.netIncome < 0 ? 'neg' : 'pos')}
        ${kpi('WACC', fmtPct(S.w.wacc), `Ke ${fmtPct(S.w.ke)} · Kd ${fmtPct(S.w.kdPre)} pre-tax`)}
        ${kpi('EFN ' + fyLabel(1), fmtK(f1.efnYear), 'New funds needed next year', f1.efnYear > 0 ? 'neg' : 'pos')}
        ${kpi('Cash conversion cycle', fmtN(wc.ccc, 1) + ' days', `Benchmark ${fmtN(S.wc.bench.ccc, 1)} days (${esc(S.wc.bench.label)})`)}
        ${kpi('EBITDA / interest', fmtX(h.cy.ebitdaCoverage), 'Below 1.0x: earnings do not cover allocated interest', h.cy.ebitdaCoverage < 1 ? 'neg' : '')}
      </div>
      <div class="grid g2">
        <div class="card"><h2>Monthly cars washed and unlimited passes</h2><p class="sub">Site car count (bars) and month-end active unlimited passes (line)</p><div class="chart-box tall"><canvas id="chCars"></canvas></div></div>
        <div class="card"><h2>Where ${fyLabel(0)} revenue went</h2><p class="sub">Revenue to net income, per the site income statement with allocated overhead</p><div class="chart-box tall"><canvas id="chBridge"></canvas></div></div>
        <div class="card"><h2>Revenue mix ${fyLabel(0)}</h2><div class="chart-box"><canvas id="chMix"></canvas></div></div>
        <div class="card"><h2>What the dashboard shows</h2>
          <div class="callout">${S.hist.py.cars < S.hist.cy.cars * 0.5 ? `The site opened during the prior year (${months.filter((m) => m.fy === 'PY' && m.siteCars > 0).length} months of activity), so the prior-year columns are a partial year. Compare run rates, not totals.` : 'Both years are full operating years.'}</div>
          <ul>
            <li><strong>Operations work:</strong> a 4-wall margin of ${fmtP(h.cy.fourWallMargin)} and ${fmt$(h.cy.revPerCar, 2)} of revenue per car. Monthly unlimited plans are ${fmtP(h.cy.memberShare)} of revenue.</li>
            <li><strong>Financing does not:</strong> allocated interest of ${fmtK(h.cy.interest)} is ${fmtX(1 / h.cy.ebitdaCoverage)} EBITDA. Allocated debt of ${fmtK(S.w.siteBook.debt)} is ${fmtX(S.w.siteBook.debtToEV)} a 10x-EBITDA site value.</li>
            <li><strong>Funding need:</strong> on current assumptions the site needs ${fmtK(f1.efnYear)} of outside funds in ${fyLabel(1)}, even though free cash flow before financing is ${fmtK(f1.fcf)}.</li>
            <li><strong>Working capital:</strong> ${fmtK(S.wc.totalCash)} could be released by moving to benchmark DSO, DIO and DPO.</li>
          </ul>
          <p class="note">Run-rate revenue (last 6 months × 2 at this year's revenue per car): ${fmtK(runRev)}.</p>
        </div>
      </div>`;
    chart('chCars', { data: { labels: months.map((m) => m.month), datasets: [
      { type: 'bar', label: 'Site cars', data: months.map((m) => m.siteCars), backgroundColor: months.map((m) => (m.fy === 'CY' ? C.s1 : '#9cc3dc')), yAxisID: 'y' },
      { type: 'line', label: 'Unlimited passes', data: months.map((m) => m.sitePasses), borderColor: C.s3, backgroundColor: C.s3, yAxisID: 'y1', tension: 0.2, pointRadius: 2 },
    ] }, options: { scales: { y: { title: { display: true, text: 'Cars' } }, y1: { position: 'right', grid: { drawOnChartArea: false }, title: { display: true, text: 'Passes' } } } } });
    const gaNet = I.ga.cy, oth = I.otherExpense.cy - I.interestTotal.cy - I.otherIncome.cy;
    const steps = [['Revenue', h.cy.revenue], ['Labor', -I.labor.cy], ['Chemicals & other COGS', -(I.costOfSales.cy - I.labor.cy)], ['Site operating exp.', -I.opex.cy], ['Allocated G&A', -gaNet], ['Depreciation & other', -oth], ['Interest', -I.interestTotal.cy]];
    let run = 0; const floating = steps.map(([l, v], i) => { const s = i === 0 ? [0, v] : [run, run + v]; run = i === 0 ? v : run + v; return s; });
    floating.push([0, run]);
    chart('chBridge', { type: 'bar', data: { labels: [...steps.map((s) => s[0]), 'Net income'], datasets: [{ label: '$', data: floating,
      backgroundColor: [C.s1, ...steps.slice(1).map(() => C.s5), run < 0 ? C.s5 : C.s2] }] },
      options: { plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => fmt$(c.raw[1] - c.raw[0]) } } }, scales: { y: moneyAxis } } });
    chart('chMix', { type: 'doughnut', data: { labels: ['Single washes', 'Monthly unlimited', 'Annual, washbooks & gift cards', 'Fleet'], datasets: [{ data: [I.singleWash.cy, I.monthlyUnlimited.cy, I.deferredRevenue.cy, I.fleetRevenue.cy], backgroundColor: [C.s1, C.s2, C.s3, C.s4] }] },
      options: { plugins: { tooltip: { callbacks: { label: (c) => `${c.label}: ${fmt$(c.raw)} (${fmtP(c.raw / I.revenue.cy)})` } } } } });
  }

  // ---------- Cost of capital ----------
  function numInput(id, val, step = 'any') { return `<input type="number" id="${id}" value="${+(+val).toFixed(4)}" step="${step}">`; }
  function buildWaccTab() {
    const m = S.mkt;
    $('#tab-wacc').innerHTML = `
      <div class="grid g-side">
        <div class="card no-print-inputs">
          <h2>Market inputs</h2><p class="sub">Editable. Defaults as of early December 2026.</p>
          <div class="form">
            <label>Risk-free rate (10-yr Treasury), %</label>${numInput('m_rf', m.rf)}
            <label>Market risk premium, %</label>${numInput('m_mrp', m.mrp)}
            <label>Size / illiquidity premium, %</label>${numInput('m_size', m.sizePremium)}
            <label>Tax rate for WACC, %</label>${numInput('m_tax', m.taxRate)}
            <label>Average comps' unlevered beta by</label><select id="m_bm"><option value="mean">Mean</option><option value="median">Median</option></select>
            <label>Capital-structure weights</label><select id="m_wm"><option value="comps">Comps' average D/V (target)</option><option value="custom">Custom D/V</option><option value="book">Site book values</option></select>
            <label>Custom D/V, %</label>${numInput('m_cdw', m.customDebtWeight)}
            <label>Cost of debt from</label><select id="m_kdm"><option value="implied">Interest ÷ average debt</option><option value="ytm">Yield to maturity</option></select>
          </div>
          <h3>Yield-to-maturity calculator</h3>
          <div class="form">
            <label>Price (% of par)</label>${numInput('y_price', m.ytm.price)}
            <label>Coupon rate, %</label>${numInput('y_coupon', m.ytm.coupon)}
            <label>Years to maturity</label>${numInput('y_years', m.ytm.years)}
            <label>Payments per year</label>${numInput('y_freq', m.ytm.freq, 1)}
          </div>
          <p class="note" id="ytmOut"></p>
        </div>
        <div>
          <div class="card"><h2>Pure-play beta: Hamada unlever → relever</h2>
            <p class="sub">β<sub>U</sub> = β<sub>L</sub> / [1 + (1 − T)·D/E] for each comparable company. Their average is then relevered at the site's target D/E.</p>
            <div class="table-wrap"><table id="compsTable"></table></div>
            <p class="note">Mister Car Wash is the only pure-play car wash company. It went private on 5/19/2026, so its beta is the last one published while it traded. The other comps are automotive aftermarket services companies, the same index Raymond James uses for car wash valuations.</p>
          </div>
          <div class="grid g2" style="margin-top:14px">
            <div class="card"><h2>WACC build-up</h2><div id="waccOut"></div></div>
            <div class="card"><h2>Components</h2><div class="chart-box"><canvas id="chWacc"></canvas></div></div>
          </div>
          <div class="card" style="margin-top:14px"><h2>Site capital structure check</h2><div id="capStruct"></div></div>
          <div class="card" style="margin-top:14px"><h2>Sources for market inputs</h2>
            <ul class="sources">
              <li>Risk-free rate 4.96% and implied equity risk premium 4.62%: Aswath Damodaran, NYU Stern, implied ERP update of December 1, 2026 (pages.stern.nyu.edu/~adamodar). The ERP and the Treasury rate are used as a matched pair.</li>
              <li>Comparable betas and debt/EV: Fox Business quote pages (DRVN 11/27/2026, VVV 12/4/2026, MNRO 11/24/2026). Mister Car Wash: last published beta (M1 Finance) and the $3.1B take-private EV from Leonard Green & Partners (completed 5/19/2026).</li>
              <li>Comp set: Raymond James <em>Car Wash Insight</em>, December 2025, Auto Services Index (Driven Brands, Valvoline, Monro, Boyd).</li>
              <li>Size premium: analyst judgment for a single-site private operator. Set it to 0 to see the textbook CAPM result.</li>
              <li>Tax: CleanCar entities are pass-through LLCs with no entity-level income tax. WACC uses a notional 25% (21% federal + Idaho 5.3% net of the federal benefit) so the result compares with taxed peers.</li>
            </ul>
          </div>
        </div>
      </div>`;
    $('#m_bm').value = m.betaMethod; $('#m_wm').value = m.weightMethod; $('#m_kdm').value = m.kdMethod;
    const bind = (id, fn) => $(id).addEventListener('input', (e) => { fn(e.target.value); recompute(); });
    bind('#m_rf', (v) => (m.rf = +v)); bind('#m_mrp', (v) => (m.mrp = +v)); bind('#m_size', (v) => (m.sizePremium = +v)); bind('#m_tax', (v) => (m.taxRate = +v));
    bind('#m_bm', (v) => (m.betaMethod = v)); bind('#m_wm', (v) => (m.weightMethod = v)); bind('#m_cdw', (v) => (m.customDebtWeight = +v)); bind('#m_kdm', (v) => (m.kdMethod = v));
    bind('#y_price', (v) => (m.ytm.price = +v)); bind('#y_coupon', (v) => (m.ytm.coupon = +v)); bind('#y_years', (v) => (m.ytm.years = +v)); bind('#y_freq', (v) => (m.ytm.freq = +v));
    renderCompsTable();
  }
  function renderCompsTable() {
    const t = $('#compsTable');
    t.innerHTML = `<thead><tr><th>Use</th><th>Company</th><th>Levered β</th><th>D/E (market)</th><th>Tax %</th><th>Unlevered β</th><th>D/V</th></tr></thead><tbody>${S.comps.map((c, i) => `
      <tr><td><input type="checkbox" data-i="${i}" data-k="use" ${c.use ? 'checked' : ''}></td>
      <td title="${esc(c.src)}"><strong>${esc(c.ticker)}</strong> ${esc(c.name)}</td>
      <td><input type="number" step="0.01" data-i="${i}" data-k="beta" value="${c.beta}"></td>
      <td><input type="number" step="0.01" data-i="${i}" data-k="de" value="${c.de}"></td>
      <td><input type="number" step="1" data-i="${i}" data-k="tax" value="${c.tax}"></td>
      <td class="bu"></td><td class="dv"></td></tr>`).join('')}</tbody><tfoot><tr class="total"><td></td><td>Average of included</td><td></td><td></td><td></td><td id="buAvg"></td><td id="dvAvg"></td></tr></tfoot>`;
    $$('input', t).forEach((inp) => inp.addEventListener('input', (e) => {
      const c = S.comps[+e.target.dataset.i]; const k = e.target.dataset.k;
      c[k] = k === 'use' ? e.target.checked : +e.target.value; recompute();
    }));
  }
  function updateWacc() {
    const w = S.w, m = S.mkt;
    $$('#compsTable tbody tr').forEach((tr, i) => {
      const c = S.comps[i]; const r = w.rows.find((x) => x.ticker === c.ticker);
      $('.bu', tr).textContent = r ? r.bu.toFixed(3) : '—'; $('.dv', tr).textContent = r ? fmtP(r.dv) : '—';
    });
    $('#buAvg').textContent = w.betaU.toFixed(3); $('#dvAvg').textContent = fmtP(w.compDV);
    $('#ytmOut').innerHTML = `YTM = <strong>${fmtPct(Model.ytm(m.ytm))}</strong> (annual, bond-equivalent). Choose "Yield to maturity" above to use it as K<sub>d</sub>.`;
    $('#waccOut').innerHTML = `
      <table>
        <tr><td>Unlevered beta (${m.betaMethod})</td><td>${w.betaU.toFixed(3)}</td></tr>
        <tr><td>Target D/V · D/E</td><td>${fmtP(w.wd)} · ${w.deTarget.toFixed(3)}</td></tr>
        <tr><td>Relevered beta = β<sub>U</sub>[1 + (1 − ${fmtP(w.T, 0)})·D/E]</td><td>${w.betaL.toFixed(3)}</td></tr>
        <tr><td>Cost of equity = ${fmtPct(m.rf)} + ${w.betaL.toFixed(3)} × ${fmtPct(m.mrp)} + ${fmtPct(m.sizePremium)}</td><td><strong>${fmtPct(w.ke)}</strong></td></tr>
        <tr><td>Pre-tax cost of debt (${m.kdMethod === 'ytm' ? 'YTM' : 'interest ÷ avg. debt'})</td><td>${fmtPct(w.kdPre)}</td></tr>
        <tr><td>After-tax cost of debt</td><td>${fmtPct(w.kdAfter)}</td></tr>
        <tr class="grand"><td>WACC = ${fmtP(w.wd)} × ${fmtPct(w.kdAfter)} + ${fmtP(w.we)} × ${fmtPct(w.ke)}</td><td>${fmtPct(w.wacc)}</td></tr>
        <tr class="check"><td>WACC without size premium</td><td>${fmtPct(w.waccNoSize)}</td></tr>
      </table>`;
    chart('chWacc', { type: 'bar', data: { labels: ['Risk-free', 'Equity risk (β×MRP)', 'Size premium', 'Cost of equity', 'After-tax Kd', 'WACC'], datasets: [{ data: [m.rf, w.betaL * m.mrp, m.sizePremium, w.ke, w.kdAfter, w.wacc], backgroundColor: [C.grey, C.s1, C.s3, C.s2, C.s4, C.s5] }] },
      options: { plugins: { legend: { display: false } }, scales: { y: { ticks: { callback: (v) => v + '%' } } } } });
    const sb = w.siteBook;
    $('#capStruct').innerHTML = `
      <table>
        <tr><td>Allocated notes payable &amp; long-term debt</td><td>${fmt$(sb.debt)}</td></tr>
        <tr><td>Book equity (incl. home-office funding)</td><td>${fmt$(sb.bookEquity)}</td></tr>
        <tr><td>Site value at 10x EBITDA (car wash M&amp;A norm, Car Wash Advisory 2024)</td><td>${fmt$(sb.evAt10x)}</td></tr>
        <tr><td>Debt ÷ site value</td><td class="${sb.debtToEV > 1 ? 'neg' : ''}">${fmtX(sb.debtToEV)}</td></tr>
      </table>
      <div class="callout ${sb.debtToEV > 1 ? 'bad' : ''}">${sb.debtToEV > 1
        ? 'Book equity is negative and allocated debt is more than the site would sell for at a market multiple. The site\'s own book weights are not a meaningful capital structure, so WACC uses the comparable companies\' average market D/V as the target.'
        : 'Allocated debt is within the site\'s market value.'} Debt is allocated to the site by its share of company fixed assets, not by what the site can carry.</div>`;
  }

  // ---------- Forecast ----------
  function buildForecastTab() {
    const a = S.a;
    const row = (label, key, step = '0.1', idx) => `<label>${label}</label><input type="number" step="${step}" data-a="${key}"${idx != null ? ` data-idx="${idx}"` : ''} value="${+(+(idx != null ? a[key][idx] : a[key])).toFixed(2)}">`;
    $('#tab-forecast').innerHTML = `
      <div class="grid g-side">
        <div class="card"><h2>Forecast drivers</h2><p class="sub">Percent-of-sales method. Defaults come from ${fyLabel(0)} actuals in the file.</p>
          <div class="form">
            ${row(fyLabel(1) + ' car-count growth, %', 'carGrowth', '0.1', 0)}
            ${row(fyLabel(2) + ' car-count growth, %', 'carGrowth', '0.1', 1)}
            ${row(fyLabel(3) + ' car-count growth, %', 'carGrowth', '0.1', 2)}
            ${row('Revenue per car growth, %', 'priceGrowth')}
            ${row('Labor, % of revenue', 'laborPct')}
            ${row('Chemicals per car, $', 'chemPerCar', '0.01')}
            ${row('Site operating expense, % of revenue', 'opexPct')}
            ${row('Allocated G&amp;A, % of revenue', 'gaPct')}
            ${row('Depreciation, % of gross depreciable PP&amp;E', 'depRate')}
            ${row('Capital expenditures, % of revenue', 'capexPct')}
            ${row('Interest rate on debt, %', 'kd', '0.01')}
            ${row('Entity income tax rate, %', 'taxRate')}
            ${row('Scheduled principal repayment, $/yr', 'principal', '1000')}
            ${row('Owner distributions, $/yr', 'distributions', '1000')}
          </div>
          <h3>Balance-sheet ratios (% of revenue)</h3>
          <div class="form">
            ${row('Cash', 'cashPct')}${row('Accounts receivable', 'arPct')}${row('Inventory', 'invPct')}${row('Prepaids', 'prepaidPct')}
            ${row('Accrued liabilities', 'accruedPct')}${row('Deferred revenue', 'deferredPct')}
            <label>Accounts payable</label><select data-a="holdAP"><option value="true">Hold flat</option><option value="false">% of revenue (${fmtPct(a.apPct)})</option></select>
            <label>Credit cards payable</label><select data-a="holdCC"><option value="true">Hold flat</option><option value="false">% of revenue (${fmtPct(a.ccPct)})</option></select>
            <label>EFN plug funded by</label><select data-a="plugTo"><option value="debt">New debt</option><option value="equity">Home-office equity</option></select>
          </div>
          <p class="note">${esc(a.carGrowthMethod)}</p>
          <p class="note">The interest rate is linked to K<sub>d</sub> on the cost-of-capital tab until you edit it here.</p>
          <button class="btn btn-ghost no-print" id="resetA">Reset to file defaults</button>
        </div>
        <div>
          <div class="card"><h2>Pro forma income statement</h2><div class="table-wrap" id="fIS"></div></div>
          <div class="card" style="margin-top:14px"><h2>Pro forma balance sheet with EFN plug</h2><div class="table-wrap" id="fBS"></div></div>
          <div class="card" style="margin-top:14px"><h2>Cash flow statement (indirect) and free cash flow</h2><div class="table-wrap" id="fCF"></div></div>
          <div class="grid g2" style="margin-top:14px">
            <div class="card"><h2>Revenue, EBITDA and net income</h2><div class="chart-box"><canvas id="chF"></canvas></div></div>
            <div class="card"><h2>External funds needed</h2><div id="efnNote"></div><div class="chart-box"><canvas id="chEFN"></canvas></div></div>
          </div>
        </div>
      </div>`;
    $('select[data-a="holdAP"]').value = String(a.holdAP); $('select[data-a="holdCC"]').value = String(a.holdCC); $('select[data-a="plugTo"]').value = a.plugTo;
    $$('#tab-forecast [data-a]').forEach((el) => el.addEventListener('input', (e) => {
      const k = e.target.dataset.a; const v = e.target.value;
      if (k === 'holdAP' || k === 'holdCC') S.a[k] = v === 'true';
      else if (k === 'plugTo') S.a[k] = v;
      else if (e.target.dataset.idx != null) S.a[k][+e.target.dataset.idx] = +v;
      else { S.a[k] = +v; if (k === 'kd') S.a.kdLinked = false; }
      recompute();
    }));
    $('#resetA').addEventListener('click', () => { S.a = Model.defaultAssumptions(S.data, S.hist, S.w); buildForecastTab(); recompute(); });
  }
  function tbl(head, rows) {
    return `<table><thead><tr>${head.map((h, i) => `<th class="${i > 2 ? 'fc' : ''}">${h}</th>`).join('')}</tr></thead><tbody>${rows.map((r) => {
      if (r.section) return `<tr class="section"><td colspan="${head.length}">${r.section}</td></tr>`;
      return `<tr class="${r.cls || ''}"><td class="${r.ind ? 'ind' + r.ind : ''}">${r.label}</td>${r.vals.map((v, i) => `<td class="${i > 1 ? 'fc' : ''} ${typeof v === 'number' && v < 0 && r.redNeg ? 'neg' : ''}">${r.fmt ? r.fmt(v) : (v == null ? '' : fmt$(v))}</td>`).join('')}</tr>`;
    }).join('')}</tbody></table>`;
  }
  function updateForecast() {
    const I = S.data.is.v, B = S.data.bs.v, h = S.hist, Y = S.f.years;
    const head = ['', fyLabel(-1) + ' A*', fyLabel(0) + ' A', ...Y.map((_, i) => fyLabel(i + 1) + ' F')];
    const r = (label, py, cy, fn, o = {}) => ({ label, vals: [py, cy, ...Y.map(fn)], ...o });
    $('#fIS').innerHTML = tbl(head, [
      r('Cars washed', I.carCount.py, I.carCount.cy, (y) => y.cars, { fmt: (v) => fmtN(v) }),
      r('Revenue per car', h.py.revPerCar, h.cy.revPerCar, (y) => y.revPerCar, { fmt: (v) => fmt$(v, 2) }),
      r('Revenue', I.revenue.py, I.revenue.cy, (y) => y.revenue, { cls: 'total' }),
      r('Labor', I.labor.py, I.labor.cy, (y) => y.labor, { ind: 1 }),
      r('Chemicals &amp; other cost of sales', I.costOfSales.py - I.labor.py, I.costOfSales.cy - I.labor.cy, (y) => y.chemicals + y.otherCOGS, { ind: 1 }),
      r('Gross profit', I.grossProfit.py, I.grossProfit.cy, (y) => y.grossProfit, { cls: 'total' }),
      r('Site operating expenses', I.opex.py, I.opex.cy, (y) => y.opex, { ind: 1 }),
      r('4-Wall operating income', I.fourWall.py, I.fourWall.cy, (y) => y.fourWall, { cls: 'total' }),
      r('Allocated G&amp;A (excl. depreciation)', I.ga.py - I.siteDep.py, I.ga.cy - I.siteDep.cy, (y) => y.ga, { ind: 1 }),
      r('Other income / (expense), non-recurring', h.py.ebitda - (I.fourWall.py - I.ga.py + I.siteDep.py), h.cy.ebitda - (I.fourWall.cy - I.ga.cy + I.siteDep.cy), () => 0, { ind: 1 }),
      r('EBITDA', h.py.ebitda, h.cy.ebitda, (y) => y.ebitda, { cls: 'total' }),
      r('Depreciation', h.py.da, h.cy.da, (y) => y.da, { ind: 1 }),
      r('EBIT', h.py.ebit, h.cy.ebit, (y) => y.ebit, { cls: 'total', redNeg: true }),
      r('Interest expense', I.interestTotal.py, I.interestTotal.cy, (y) => y.interest, { ind: 1 }),
      r('Income tax', I.incomeTax.py, I.incomeTax.cy, (y) => y.tax, { ind: 1 }),
      r('Net income', I.netIncome.py, I.netIncome.cy, (y) => y.netIncome, { cls: 'grand', redNeg: true }),
    ]) + `<p class="note">*Prior year is a partial year if the site opened during it. A = actual, F = forecast. Interest is charged on beginning-of-year debt plus any earlier EFN borrowing, which avoids a circular calculation.</p>`;
    const bs = (label, cyv, fn, o = {}) => ({ label, vals: [B[o.key]?.py ?? null, cyv, ...Y.map(fn)], ...o });
    const totLiabA = (k) => B.totalLiabilities[k];
    $('#fBS').innerHTML = tbl(head, [
      { section: 'Assets' },
      bs('Cash &amp; deposits in transit', B.cash.cy, (y) => y.cash, { key: 'cash', ind: 1 }),
      bs('Accounts receivable', B.ar.cy, (y) => y.ar, { key: 'ar', ind: 1 }),
      bs('Inventory &amp; site supplies', B.inventory.cy, (y) => y.inventory, { key: 'inventory', ind: 1 }),
      bs('Prepaid expenses &amp; deposits', B.prepaid.cy, (y) => y.prepaid, { key: 'prepaid', ind: 1 }),
      bs('Total current assets', B.totalCurrentAssets.cy, (y) => y.totalCA, { key: 'totalCurrentAssets', cls: 'total' }),
      bs('Net property &amp; equipment', B.netPPE.cy, (y) => y.netPPE, { key: 'netPPE', ind: 1 }),
      { label: 'Other assets', vals: [B.rou.py + B.deposits.py, B.rou.cy + B.deposits.cy, ...Y.map((y) => y.rou + y.deposits)], ind: 1 },
      bs('Total assets', B.totalAssets.cy, (y) => y.totalAssets, { key: 'totalAssets', cls: 'grand' }),
      { section: 'Liabilities &amp; equity' },
      bs('Accounts payable', B.ap.cy, (y) => y.ap, { key: 'ap', ind: 1 }),
      bs('Credit cards payable', B.creditCards.cy, (y) => y.creditCards, { key: 'creditCards', ind: 1 }),
      bs('Accrued liabilities &amp; taxes', B.accrued.cy, (y) => y.accrued, { key: 'accrued', ind: 1 }),
      bs('Deferred revenue', B.deferredRevenue.cy, (y) => y.deferredRevenue, { key: 'deferredRevenue', ind: 1 }),
      bs('Operating lease liabilities', B.leaseLiab.cy, (y) => y.leaseLiab, { key: 'leaseLiab', ind: 1 }),
      bs('Notes payable &amp; long-term debt', B.debt.cy, (y) => y.debt, { key: 'debt', ind: 1 }),
      { label: `EFN plug (cumulative, ${S.a.plugTo === 'debt' ? 'new debt' : 'home-office equity'})`, vals: [0, 0, ...Y.map((y) => y.efnCum)], cls: 'plug', ind: 1 },
      { label: 'Total liabilities', vals: [totLiabA('py'), totLiabA('cy'), ...Y.map((y) => y.totalLiab)], cls: 'total' },
      bs("Owners' capital, draws &amp; APIC", B.ownersCapital.cy, (y) => y.ownersCapital, { key: 'ownersCapital', ind: 1 }),
      bs('Retained earnings', B.retainedEarnings.cy, (y) => y.retainedEarnings, { key: 'retainedEarnings', ind: 1 }),
      bs('Home office / intercompany funding', B.homeOffice.cy, (y) => y.homeOffice, { key: 'homeOffice', ind: 1 }),
      { label: 'Total equity', vals: [B.totalEquity.py, B.totalEquity.cy, ...Y.map((y) => y.totalEquity)], cls: 'total', redNeg: true },
      { label: 'Total liabilities &amp; equity', vals: [B.totalLE.py, B.totalLE.cy, ...Y.map((y) => y.totalLiab + y.totalEquity)], cls: 'grand' },
      { label: 'Check: assets − liabilities − equity', vals: [B.totalAssets.py - B.totalLE.py, B.totalAssets.cy - B.totalLE.cy, ...Y.map((y) => y.totalAssets - y.totalLiab - y.totalEquity)], cls: 'check' },
    ]);
    const hc = S.hc;
    $('#fCF').innerHTML = tbl(['', '', fyLabel(0) + ' A (derived)', ...Y.map((_, i) => fyLabel(i + 1) + ' F')], [
      { section: 'Operating activities' },
      { label: 'Net income', vals: [null, hc.ni, ...Y.map((y) => y.netIncome)], ind: 1 },
      { label: 'Depreciation', vals: [null, hc.da, ...Y.map((y) => y.da)], ind: 1 },
      { label: 'Change in receivables, inventory &amp; prepaids', vals: [null, hc.wc.ar + hc.wc.inventory + hc.wc.prepaid, ...Y.map((y) => y.dWC.ar + y.dWC.inventory + y.dWC.prepaid)], ind: 1 },
      { label: 'Change in payables, accruals &amp; deferred revenue', vals: [null, hc.wc.ap + hc.wc.creditCards + hc.wc.accrued + hc.wc.deferredRevenue + hc.leaseNet, ...Y.map((y) => y.dWC.ap + y.dWC.creditCards + y.dWC.accrued + y.dWC.deferredRevenue)], ind: 1 },
      { label: 'Cash from operations', vals: [null, hc.cfo, ...Y.map((y) => y.cfo)], cls: 'total' },
      { label: 'Capital expenditures &amp; other investing', vals: [null, hc.cfi, ...Y.map((y) => y.cfi)], ind: 1 },
      { label: 'Change in allocated debt', vals: [null, hc.debtChange, ...Y.map((y) => y.cff - y.efnYear + S.a.distributions)], ind: 1 },
      { label: 'Owner / home-office funding (distributions)', vals: [null, hc.equityChange, ...Y.map(() => -S.a.distributions)], ind: 1 },
      { label: 'EFN: new external funds', vals: [null, null, ...Y.map((y) => y.efnYear)], cls: 'plug', ind: 1 },
      { label: 'Allocation adjustments (change in allocation %)', vals: [null, hc.recon, ...Y.map(() => 0)], ind: 1 },
      { label: 'Net change in cash', vals: [null, hc.net, ...Y.map((y) => y.netCash)], cls: 'grand' },
      { label: 'Check vs. balance-sheet change in cash', vals: [null, hc.check, ...Y.map((y) => y.cashCheck)], cls: 'check' },
      { section: 'Free cash flow (to the firm)' },
      { label: `EBIT × (1 − ${fmtP(S.w.T, 0)} notional tax) = NOPAT`, vals: [null, hc.nopat, ...Y.map((y) => y.nopat)], ind: 1 },
      { label: '+ Depreciation', vals: [null, hc.da, ...Y.map((y) => y.da)], ind: 1 },
      { label: '− Capital expenditures', vals: [null, -hc.capex, ...Y.map((y) => -y.capex)], ind: 1 },
      { label: '− Increase in net operating working capital', vals: [null, -hc.deltaNWC, ...Y.map((y) => -y.deltaNWC)], ind: 1 },
      { label: 'Free cash flow', vals: [null, hc.nopat + hc.da - hc.capex - hc.deltaNWC, ...Y.map((y) => y.fcf)], cls: 'grand', redNeg: true },
    ]) + `<p class="note">The ${fyLabel(0)} cash flow is derived from the two balance sheets. Overhead balances (debt, equity, accumulated depreciation) are allocated by the site's share of company fixed assets, and that share changed between years. "Allocation adjustments" is the part of the balance-sheet change that came from re-allocation rather than from site cash flows.</p>`;
    const f1 = Y[0];
    $('#efnNote').innerHTML = `<div class="callout ${f1.efnYear > 0 ? 'warn' : 'good'}">${fyLabel(1)} EFN: <strong>${fmt$(f1.efnYear)}</strong>. The site's free cash flow of ${fmt$(f1.fcf)} does not cover interest of ${fmt$(f1.interest)}, so new funding comes from ${S.a.plugTo === 'debt' ? 'debt' : 'the home office'}.</div>
      <div class="formula">EFN = Projected assets − Projected liabilities − Projected equity
    = ${fmt$(f1.totalAssets)} − ${fmt$(f1.totalLiab - (S.a.plugTo === 'debt' ? f1.efnCum : 0))} − ${fmt$(f1.totalEquity - (S.a.plugTo === 'equity' ? f1.efnCum : 0))}
    = ${fmt$(f1.efnCum)}</div>`;
    chart('chF', { type: 'bar', data: { labels: head.slice(1), datasets: [
      { label: 'Revenue', data: [I.revenue.py, I.revenue.cy, ...Y.map((y) => y.revenue)], backgroundColor: C.s1 },
      { label: 'EBITDA', data: [h.py.ebitda, h.cy.ebitda, ...Y.map((y) => y.ebitda)], backgroundColor: C.s2 },
      { label: 'Net income', data: [I.netIncome.py, I.netIncome.cy, ...Y.map((y) => y.netIncome)], backgroundColor: C.s5 },
    ] }, options: { scales: { y: moneyAxis } } });
    chart('chEFN', { type: 'bar', data: { labels: Y.map((_, i) => fyLabel(i + 1)), datasets: [
      { label: 'EFN this year', data: Y.map((y) => y.efnYear), backgroundColor: C.s3 },
      { label: 'Free cash flow', data: Y.map((y) => y.fcf), backgroundColor: C.s2 },
      { label: 'Interest', data: Y.map((y) => y.interest), backgroundColor: C.s5 },
    ] }, options: { scales: { y: moneyAxis } } });
  }

  // ---------- Working capital ----------
  function buildWcTab() {
    const b = S.bench, c = S.credit;
    const fi = (label, key, obj, step = '0.1') => `<label>${label}</label><input type="number" step="${step}" data-o="${obj}" data-k="${key}" value="${+(+(obj === 'b' ? b : c)[key]).toFixed(2)}">`;
    $('#tab-wc').innerHTML = `
      <div class="grid g-side">
        <div class="card"><h2>Settings</h2>
          <div class="form">
            <label>Balances used</label><select id="wcAvg"><option value="end">Year-end</option><option value="avg">Average of two year-ends</option></select>
          </div>
          <h3>Benchmark (default: Mister Car Wash FY2025 10-K)</h3>
          <div class="form">${fi('DSO, days', 'dso', 'b')}${fi('DIO, days', 'dio', 'b')}${fi('DPO, days', 'dpo', 'b')}</div>
          <p class="note">MCW FY2025: receivables $0.64M, inventory $5.49M and payables $27.82M on revenue of $1,051.7M. FY2025 cost of revenue is not broken out, so the FY2024 ratio (29.2% of revenue) is applied.</p>
          <h3>Credit-policy change (fleet accounts)</h3>
          <div class="form">
            ${fi('Annual credit sales, $', 'sales', 'c', '100')}
            ${fi('Current DSO on credit sales', 'dso0', 'c', '1')}
            ${fi('Proposed DSO', 'dso1', 'c', '1')}
            ${fi('Change in credit sales, %', 'salesChange', 'c')}
            ${fi('Variable cost ratio, %', 'vcRatio', 'c', '1')}
            ${fi('Bad debts now, % of sales', 'bad0', 'c')}
            ${fi('Bad debts proposed, %', 'bad1', 'c')}
            ${fi('Proposed cash discount, %', 'disc1', 'c')}
            ${fi('Customers taking discount, %', 'discTake1', 'c', '1')}
          </div>
        </div>
        <div>
          <div class="card"><h2>Days and cash conversion cycle</h2><div class="table-wrap" id="wcTable"></div></div>
          <div class="grid g2" style="margin-top:14px">
            <div class="card"><h2>Site vs. benchmark</h2><div class="chart-box"><canvas id="chWC"></canvas></div></div>
            <div class="card"><h2>Cash released by closing benchmark gaps</h2><div id="wcGaps"></div></div>
          </div>
          <div class="card" style="margin-top:14px"><h2>Credit-policy analysis</h2><div id="cpOut"></div></div>
        </div>
      </div>`;
    $('#wcAvg').addEventListener('input', (e) => { S.wcOpts.useAverage = e.target.value === 'avg'; recompute(); });
    $$('#tab-wc [data-o]').forEach((el) => el.addEventListener('input', (e) => {
      const o = e.target.dataset.o === 'b' ? S.bench : S.credit; o[e.target.dataset.k] = +e.target.value;
      if (e.target.dataset.o === 'b') { S.bench.ccc = S.bench.dso + S.bench.dio - S.bench.dpo; S.bench.label = 'Custom benchmark'; }
      recompute();
    }));
  }
  function updateWc() {
    const wc = S.wc, p = wc.py, c = wc.cy, b = wc.bench;
    const d1 = (v) => fmtN(v, 1);
    $('#wcTable').innerHTML = `<table><thead><tr><th>Metric</th><th>Formula</th><th>${fyLabel(-1)}*</th><th>${fyLabel(0)}</th><th>${esc(b.label)}</th><th>Gap (days)</th></tr></thead><tbody>
      <tr><td>Days sales outstanding (DSO)</td><td>AR ÷ (Revenue/365)</td><td>${d1(p.dso)}</td><td>${d1(c.dso)}</td><td>${d1(b.dso)}</td><td>${d1(c.dso - b.dso)}</td></tr>
      <tr><td>Days inventory outstanding (DIO)</td><td>Inventory ÷ (Cost of sales/365)</td><td>${d1(p.dio)}</td><td>${d1(c.dio)}</td><td>${d1(b.dio)}</td><td>${d1(c.dio - b.dio)}</td></tr>
      <tr><td>Days payables outstanding (DPO)</td><td>AP ÷ (Cost of sales/365)</td><td>${d1(p.dpo)}</td><td>${d1(c.dpo)}</td><td>${d1(b.dpo)}</td><td>${d1(c.dpo - b.dpo)}</td></tr>
      <tr class="grand"><td>Cash conversion cycle</td><td>DSO + DIO − DPO</td><td>${d1(p.ccc)}</td><td>${d1(c.ccc)}</td><td>${d1(b.ccc)}</td><td>${d1(c.ccc - b.ccc)}</td></tr>
      <tr class="check"><td>DIO on chemicals &amp; supplies only</td><td>Inventory ÷ (non-labor cost of sales/365)</td><td>${d1(p.dioMat)}</td><td>${d1(c.dioMat)}</td><td></td><td></td></tr>
    </tbody></table>
    <p class="note">*Partial prior year: the ratios are distorted by a few months of revenue against full year-end balances.</p>
    ${c.ap < 0 || c.apAll < 0 ? `<div class="callout bad">Accounts payable of ${fmt$(c.ap)} and credit cards payable of ${fmt$(S.data.bs.v.creditCards.cy)} carry <strong>debit</strong> balances, so DPO is negative: the site is effectively prepaying suppliers. Likely causes are payments posted before invoices, card payments applied ahead of charges, or allocation of corporate balances. Reconcile these accounts before relying on DPO.</div>` : ''}
    ${c.dioMat > 120 ? `<div class="callout warn">Inventory equals <strong>${d1(c.dioMat)} days</strong> of chemicals and supplies used. Much of it is allocated warehouse parts and tools, not soap. Review what is held at the site versus the warehouse.</div>` : ''}`;
    $('#wcGaps').innerHTML = `<table><thead><tr><th>Item</th><th>Site</th><th>Bench</th><th>Cash released</th><th>Annual value at WACC</th></tr></thead><tbody>
      ${wc.gaps.map((g) => `<tr><td>${g.item}</td><td>${d1(g.site)}</td><td>${d1(g.bench)}</td><td>${fmt$(g.cash)}</td><td>${fmt$(g.annualValue)}</td></tr>`).join('')}
      <tr class="grand"><td>Total</td><td></td><td></td><td>${fmt$(wc.totalCash)}</td><td>${fmt$(wc.totalAnnual)}</td></tr></tbody></table>
      <p class="note">Cash released = gap in days × daily revenue (DSO) or daily cost of sales (DIO, DPO). This is a one-time release; the annual value is the release × WACC (${fmtPct(S.w.wacc)}). It also reduces next year's EFN.</p>`;
    chart('chWC', { type: 'bar', data: { labels: ['DSO', 'DIO', 'DPO', 'CCC'], datasets: [
      { label: fyLabel(0), data: [c.dso, c.dio, c.dpo, c.ccc], backgroundColor: C.s1 },
      { label: b.label, data: [b.dso, b.dio, b.dpo, b.ccc], backgroundColor: C.s3 },
    ] }, options: { scales: { y: { title: { display: true, text: 'Days' } } } } });
    const cp = S.cp, cr = S.credit;
    $('#cpOut').innerHTML = `<table><thead><tr><th></th><th>Current policy</th><th>Proposed policy</th><th>Change</th></tr></thead><tbody>
      <tr><td>Credit sales</td><td>${fmt$(cp.s0)}</td><td>${fmt$(cp.s1)}</td><td>${fmt$(cp.s1 - cp.s0)}</td></tr>
      <tr><td>Receivables = Sales/365 × DSO</td><td>${fmt$(cp.ar0)}</td><td>${fmt$(cp.ar1)}</td><td>${fmt$(cp.ar1 - cp.ar0)}</td></tr>
      <tr><td>Contribution = Sales × (1 − VC%)</td><td>${fmt$(cp.contrib0)}</td><td>${fmt$(cp.contrib1)}</td><td>${fmt$(cp.contrib1 - cp.contrib0)}</td></tr>
      <tr><td>− Carrying cost = AR × VC% × WACC</td><td>${fmt$(-cp.carry0)}</td><td>${fmt$(-cp.carry1)}</td><td>${fmt$(cp.carry0 - cp.carry1)}</td></tr>
      <tr><td>− Bad debts</td><td>${fmt$(-cp.bd0)}</td><td>${fmt$(-cp.bd1)}</td><td>${fmt$(cp.bd0 - cp.bd1)}</td></tr>
      <tr><td>− Discounts</td><td>${fmt$(-cp.disc0)}</td><td>${fmt$(-cp.disc1)}</td><td>${fmt$(cp.disc0 - cp.disc1)}</td></tr>
      <tr class="grand"><td>Pre-tax profit from credit sales</td><td>${fmt$(cp.profit0)}</td><td>${fmt$(cp.profit1)}</td><td class="${cp.delta >= 0 ? 'pos' : 'neg'}">${fmt$(cp.delta)}</td></tr></tbody></table>
      <div class="callout ${cp.delta >= 0 ? 'good' : 'warn'}">Moving fleet terms from ${fmtN(cr.dso0)} to ${fmtN(cr.dso1)} days releases <strong>${fmt$(cp.cashReleased)}</strong> of cash and changes annual pre-tax profit by <strong>${fmt$(cp.delta)}</strong>. ${cp.delta >= 0 ? 'The proposed policy is better.' : 'The proposed policy costs more in lost sales than it saves.'}</div>
      <p class="note">Default credit sales are the site's fleet revenue. Default current DSO = site receivables ÷ fleet revenue × 365, which overstates fleet days if receivables include other items (card settlements, reissued paychecks).</p>`;
  }

  // ---------- Statements (as reported) ----------
  function buildStatementsTab() {
    $('#tab-statements').innerHTML = `<div class="grid g2">
      <div class="card"><h2>Income statement as reported</h2><p class="sub">${esc(S.data.title)} · GL-account detail from the workbook</p><div class="table-wrap" id="stIS"></div></div>
      <div class="card"><h2>Balance sheet as reported</h2><div class="table-wrap" id="stBS"></div>
        <h2 style="margin-top:18px">Key ratios</h2><div class="table-wrap" id="stRatios"></div></div></div>`;
  }
  function updateStatements() {
    const L = S.data.is.lines; const I = S.data.is.v;
    const depth = (l) => (l.isTotal ? 1 : l.code ? 2 : 0);
    $('#stIS').innerHTML = `<table><thead><tr><th>Line</th><th>${esc(S.data.is.pyLabel)}</th><th>${esc(S.data.is.cyLabel)}</th><th>% of income</th></tr></thead><tbody>${L.filter((l) => !(l.isHeader && !l.code) || true).map((l) => {
      if (l.isHeader) return `<tr class="section"><td colspan="4">${esc(l.label)}</td></tr>`;
      const big = /^(gross profit|4 wall|net ordinary|net income|total - income|net other)/i.test(l.label);
      return `<tr class="${big ? 'grand' : l.isTotal ? 'total' : ''}"><td class="ind${depth(l)}">${esc(l.label)}</td><td>${/car count|passes/i.test(l.label) ? fmtN(l.py) : /per car|share/i.test(l.label) ? fmtN(l.py, 2) : fmt$(l.py)}</td><td>${/car count|passes/i.test(l.label) ? fmtN(l.cy) : /per car|share/i.test(l.label) ? fmtN(l.cy, 2) : fmt$(l.cy)}</td><td>${l.code && !/^xx/.test(l.code) || l.isTotal || big ? fmtP(l.cy / I.revenue.cy) : ''}</td></tr>`;
    }).join('')}</tbody></table>`;
    const B = S.data.bs.v; const rows = [
      ['Cash & deposits in transit', 'cash', 1], ['Accounts receivable', 'ar', 1], ['Inventory & site supplies', 'inventory', 1], ['Prepaid expenses & deposits', 'prepaid', 1], ['Total current assets', 'totalCurrentAssets', 't'],
      ['Land', 'land', 1], ['Buildings & improvements', 'buildings', 1], ['Equipment, signs, vehicles & other', 'equipment', 1], ['Less: accumulated depreciation', 'accumDep', 1], ['Net property & equipment', 'netPPE', 't'],
      ['Right-of-use lease assets', 'rou', 1], ['Deposits & other assets', 'deposits', 1], ['TOTAL ASSETS', 'totalAssets', 'g'],
      ['Accounts payable', 'ap', 1], ['Credit cards payable', 'creditCards', 1], ['Accrued liabilities & taxes', 'accrued', 1], ['Deferred revenue', 'deferredRevenue', 1], ['Operating lease liabilities', 'leaseLiab', 1], ['Notes payable & long-term debt', 'debt', 1], ['Total liabilities', 'totalLiabilities', 't'],
      ["Owners' capital, draws & APIC", 'ownersCapital', 1], ['Retained earnings', 'retainedEarnings', 1], ['Home office / intercompany funding', 'homeOffice', 1], ['Total equity', 'totalEquity', 't'], ['TOTAL LIABILITIES & EQUITY', 'totalLE', 'g']];
    $('#stBS').innerHTML = `<table><thead><tr><th></th><th>${esc(S.data.bs.pyDate)}</th><th>${esc(S.data.bs.cyDate)}</th><th>Change</th></tr></thead><tbody>${rows.map(([l, k, t]) => `<tr class="${t === 'g' ? 'grand' : t === 't' ? 'total' : ''}"><td class="${t === 1 ? 'ind1' : ''}">${esc(l)}</td><td>${fmt$(B[k].py)}</td><td>${fmt$(B[k].cy)}</td><td>${fmt$(B[k].cy - B[k].py)}</td></tr>`).join('')}</tbody></table>`;
    const h = S.hist, mb = Model.MCW_BENCH;
    $('#stRatios').innerHTML = `<table><thead><tr><th>Ratio</th><th>${fyLabel(0)}</th><th>MCW FY2025</th></tr></thead><tbody>
      <tr><td>Current ratio</td><td>${h.cy.currentRatio == null ? 'n/m (current liabilities net to a debit)' : fmtX(h.cy.currentRatio)}</td><td>${fmtX(mb.currentRatio)}</td></tr>
      <tr><td>Total liabilities ÷ total assets</td><td>${fmtP(h.cy.debtToAssets)}</td><td>${fmtP(mb.debtToAssets)}</td></tr>
      <tr><td>Times interest earned (EBIT ÷ interest)</td><td>${fmtX(h.cy.tie)}</td><td>${fmtX(mb.tie)}</td></tr>
      <tr><td>EBITDA margin</td><td>${fmtP(h.cy.ebitda / h.cy.revenue)}</td><td>${fmtP(mb.adjEbitdaMargin)} (adj.)</td></tr>
      <tr><td>Return on invested capital (NOPAT ÷ IC)</td><td>${fmtP(S.hc.roic)}</td><td></td></tr>
      <tr><td>Economic value added (NOPAT − IC × WACC)</td><td class="neg">${fmt$(S.hc.eva)}</td><td></td></tr>
    </tbody></table>`;
  }

  // ---------- Recommendations ----------
  function recommendations() {
    const h = S.hist, w = S.w, wc = S.wc, f1 = S.f.years[0], I = S.data.is.v, B = S.data.bs.v, a = S.a;
    const recs = [];
    // 1. Capital structure / allocated debt
    const supportable = h.cy.ebitda * 10 * 0.6; // 60% LTV of a 10x site value
    const excessDebt = Math.max(0, B.debt.cy - supportable);
    recs.push({ title: 'Right-size the debt allocated to this site and refinance the expensive tranche', tags: ['Cost of capital', 'Financing'],
      body: `Allocated debt is ${fmt$(B.debt.cy)}, which is ${fmtX(w.siteBook.debtToEV)} the site's value at 10x EBITDA. The implied interest rate is ${fmtPct(h.kdImplied)}. At 60% loan-to-value the site supports about ${fmt$(supportable)} of debt. Fund the remaining ${fmt$(excessDebt)} at the company level or with home-office equity, and judge the site on 4-wall and EBITDA results rather than on allocated interest. If the Tranche B borrowing can be refinanced 200 bp lower, site interest falls by the amount shown.`,
      impact: B.debt.cy * 0.02, impactLabel: 'interest saved per year (−200 bp)' });
    // 2. Membership growth
    const passesNow = h.cy.passes, passPer100 = (passesNow / (h.cy.cars / 12)) * 100;
    const memberRevPerPass = I.monthlyUnlimited.cy / passesNow;
    const addPasses = Math.round(passesNow * 0.10);
    recs.push({ title: 'Grow unlimited memberships 10%', tags: ['Revenue'],
      body: `The site averaged ${fmtN(passesNow)} active passes. Each brings in about ${fmt$(memberRevPerPass)} a year in monthly-plan revenue. Industry data (Rinsed, via Raymond James, Dec 2025) puts a member's 36-month value at roughly 7x a retail customer's. Sites with more than 4k members convert retail customers at about 11%, against 2.4% for sites under 2k. Adding ${fmtN(addPasses)} passes through tunnel-exit sign-ups and plate-recognition offers to repeat retail plates adds revenue at the site's ${fmtP(h.cy.fourWallMargin)} 4-wall margin.`,
      impact: addPasses * memberRevPerPass * h.cy.fourWallMargin, impactLabel: `4-wall income per year (${fmt$(addPasses * memberRevPerPass)} revenue)` });
    // 3. Working capital
    recs.push({ title: 'Release working capital: inventory, receivables and payables', tags: ['Short-term assets'],
      body: `The cash conversion cycle is ${fmtN(wc.cy.ccc, 1)} days, against ${fmtN(wc.bench.ccc, 1)} for ${esc(wc.bench.label)}. Inventory is ${fmtN(wc.cy.dio, 1)} days of cost of sales (${fmtN(wc.cy.dioMat, 0)} days of chemicals and supplies). Payables carry a debit balance. Three actions: move chemicals to vendor-managed or consignment stock, reconcile and stop prepaying AP and credit cards, and put fleet accounts on card-on-file or net-15 terms. Closing the benchmark gaps releases ${fmt$(wc.totalCash)} once, which cuts ${fyLabel(1)} EFN by the same amount.`,
      impact: wc.totalCash, impactLabel: `one-time cash (${fmt$(wc.totalAnnual)}/yr at WACC)` });
    // 4. Labor productivity
    const laborTarget = h.cy.laborPerCar * 0.9;
    recs.push({ title: 'Hold labor per car as volume grows', tags: ['Operations'],
      body: `Labor per car fell from ${fmt$(h.py.laborPerCar, 2)} to ${fmt$(h.cy.laborPerCar, 2)} as volume ramped. Labor is still ${fmtP(I.labor.cy / I.revenue.cy)} of revenue. Staff to car-count forecasts by daypart and keep overtime near this year's low level. A 10% cut to ${fmt$(laborTarget, 2)} per car on ${fyLabel(1)} volume saves the amount shown.`,
      impact: f1.cars * (h.cy.laborPerCar - laborTarget), impactLabel: `per year at ${fmtN(f1.cars)} cars` });
    // 5. Funding plan
    recs.push({ title: `Plan for ${fmt$(f1.efnYear)} of external funding in ${fyLabel(1)}`, tags: ['Forecast', 'EFN'],
      body: `Free cash flow is positive (${fmt$(f1.fcf)}), but interest of ${fmt$(f1.interest)} leaves an EFN of ${fmt$(f1.efnYear)} in ${fyLabel(1)} and ${fmt$(S.f.years[S.f.years.length - 1].efnCum)} over three years. The working-capital release and debt right-sizing above cover most of it. Without them, budget this amount as a home-office contribution rather than more site-level borrowing at ${fmtPct(a.kd)}.`,
      impact: f1.efnYear, impactLabel: 'funding need next year', neutral: true });
    // 6. Value creation
    const ebitNeeded = (S.hc.investedCapital * w.wacc / 100) / (1 - w.T);
    recs.push({ title: 'Value test: return on capital vs. WACC', tags: ['Cost of capital'],
      body: `ROIC is ${fmtP(S.hc.roic)} against a WACC of ${fmtPct(w.wacc)}. Covering WACC on ${fmt$(S.hc.investedCapital)} of invested capital takes EBIT of about ${fmt$(ebitNeeded)}, against ${fmt$(h.cy.ebit)} this year. Use ${fmtPct(w.wacc)} as the hurdle rate for any capex or new-site decision. At ${fmt$(h.cy.ebitda)} of EBITDA, this site's capital cost exceeds what it earns today.`,
      impact: S.hc.eva, impactLabel: 'economic value added this year', neutral: true });
    return recs;
  }
  function renderRecs() {
    const recs = recommendations();
    $('#tab-recs').innerHTML = `<div class="card" style="margin-bottom:14px"><h2>Recommendations for CleanCar management</h2><p class="sub">Generated from the uploaded figures and the assumptions on the other tabs. Change an input and these update.</p></div>` +
      recs.map((r) => `<div class="rec"><div><h3>${esc(r.title)}</h3><div>${r.tags.map((t) => `<span class="tag">${esc(t)}</span>`).join('')}</div><p>${r.body}</p></div>
        <div class="impact"><div class="amt ${r.neutral ? (r.impact < 0 ? 'neg' : '') : ''}" style="${r.neutral ? 'color:inherit' : ''}">${fmt$(r.impact)}</div><div class="lbl">${esc(r.impactLabel)}</div></div></div>`).join('') +
      `<p class="note no-print">Use Print / PDF in the header to save the whole dashboard.</p>`;
  }

  // ---------- PWA ----------
  let deferredPrompt = null;
  window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); deferredPrompt = e; $('#installBtn').hidden = false; });
  document.addEventListener('DOMContentLoaded', () => {
    wireUpload();
    $('#installBtn').addEventListener('click', async () => { if (!deferredPrompt) return; deferredPrompt.prompt(); await deferredPrompt.userChoice; deferredPrompt = null; $('#installBtn').hidden = true; });
    if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});
  });
  // test hook (no data leaves the page)
  window.__dashboard = { state: S, loadFile };
})();
