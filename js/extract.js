/*
 * Turns the raw workbook grid into structured site financials.
 * Lines are found by GL account code or by label text, not by fixed row numbers,
 * so next year's file in the same layout (rows added or removed) still works.
 * If a formula cell has no cached value (file saved by a tool that does not
 * calculate), the line is rebuilt from the hidden Data_PL / Data_BS tabs.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./formula.js'));
  else root.Extract = factory(root.Formula);
})(typeof self !== 'undefined' ? self : this, function (Formula) {
  'use strict';

  const norm = (s) => String(s == null ? '' : s).toLowerCase().replace(/[’']/g, "'").replace(/\s+/g, ' ').trim();
  const num = (v) => (typeof v === 'number' && Number.isFinite(v) ? v : null);

  function findSheet(wb, patterns) {
    for (const p of patterns) {
      const hit = wb.order.find((n) => p.test(n));
      if (hit) return wb.sheets[hit];
    }
    return null;
  }
  function rowsOf(sheet) {
    const rows = [];
    for (let r = 1; r <= sheet.maxRow; r++) {
      const a = sheet.cells['A' + r];
      rows.push({ r, label: a == null ? '' : String(a) });
    }
    return rows;
  }

  // ---------- Income statement ----------
  function parseIncome(wb, warnings) {
    const sh = findSheet(wb, [/^income statement$/i, /income/i]);
    if (!sh) throw new Error('Could not find an "Income Statement" tab.');
    // locate header row and the prior / current year columns
    let headerRow = null, pyCol = null, cyCol = null;
    for (let r = 1; r <= Math.min(30, sh.maxRow); r++) {
      for (let c = 1; c <= sh.maxCol; c++) {
        const col = colName(c); const v = norm(sh.cells[col + r]);
        if (v.startsWith('prior year')) { pyCol = col; headerRow = r; }
        if (v.startsWith('current year')) { cyCol = col; headerRow = r; }
      }
      if (pyCol && cyCol) break;
    }
    if (!pyCol || !cyCol) throw new Error('Income Statement: could not find "Prior Year" and "Current Year" columns.');
    const pyLabel = String(sh.cells[pyCol + headerRow]).replace(/\n/g, ' ').replace(/^prior year\s*/i, '');
    const cyLabel = String(sh.cells[cyCol + headerRow]).replace(/\n/g, ' ').replace(/^current year\s*/i, '');

    const dataPL = buildDataPL(wb);
    const lines = [];
    let rebuilt = 0;
    for (const { r, label } of rowsOf(sh)) {
      if (r <= headerRow || !label) continue;
      if (/^notes?:/i.test(label) || /^\d+\.\s/.test(label)) continue;
      let py = num(sh.cells[pyCol + r]); let cy = num(sh.cells[cyCol + r]);
      const fpy = sh.formulas[pyCol + r];
      const code = (/^(\d{3,6}|xx\d+)\s*-/.exec(label) || [])[1] || null;
      // rebuild GL lines from Data_PL when cached values are missing
      if ((py === null || cy === null) && fpy && /Data_PL/i.test(fpy) && dataPL && code) {
        const sign = /^=\s*-/.test(fpy) ? -1 : 1;
        const d = dataPL['a' + code];
        if (d) { py = sign * d.py; cy = sign * d.cy; rebuilt++; }
      }
      lines.push({ r, label, code, py, cy, isTotal: /^total\b/i.test(label), isHeader: py === null && cy === null });
    }
    if (rebuilt) warnings.push(`Income Statement: ${rebuilt} GL lines had no saved values and were rebuilt from the hidden Data_PL tab. Totals are recomputed from those lines.`);

    const byCode = (c) => lines.find((l) => l.code === c && !l.isTotal && !l.isHeader);
    const byTotalCode = (c) => lines.find((l) => l.isTotal && new RegExp('^total\\s*-\\s*' + c + '\\b', 'i').test(l.label));
    const byLabel = (re) => lines.find((l) => re.test(l.label) && !l.isHeader);
    const pick = (line) => (line ? { py: line.py || 0, cy: line.cy || 0 } : null);
    const zero = { py: 0, cy: 0 };

    // If totals are missing (no cached values), rebuild them from the detail lines.
    recomputeTotals(lines);

    const v = {
      carCount: pick(byLabel(/total car count/i)) || zero,
      passes: pick(byLabel(/unlimited passes/i)) || zero,
      singleWash: pick(byCode('41011')) || zero,
      monthlyUnlimited: pick(byCode('41012')) || zero,
      carWashRevenue: pick(byTotalCode('41000')) || zero,
      deferredRevenue: pick(byTotalCode('42000')) || zero,
      fleetRevenue: pick(byTotalCode('43000')) || zero,
      allowances: pick(byTotalCode('45000')) || zero,
      revenue: pick(byLabel(/^total\s*-\s*income$/i)) || pick(byTotalCode('40000')),
      costOfSales: pick(byLabel(/^total\s*-\s*cost of sales$/i)) || zero,
      labor: pick(byTotalCode('51000')) || zero,
      chemicals: pick(byTotalCode('55100')) || zero,
      grossProfit: pick(byLabel(/^gross profit$/i)) || zero,
      opex: pick(byLabel(/^total\s*-\s*operating expenses$/i)) || zero,
      utilities: pick(byTotalCode('60600')) || zero,
      merchantFees: pick(byCode('60502')) || zero,
      fourWall: pick(byLabel(/4\s*wall operating income$/i)) || zero,
      ga: pick(byLabel(/^total\s*-\s*general and administrative$/i)) || zero,
      hqExpense: pick(byTotalCode('65200')) || zero,
      siteDep: pick(byCode('55050')) || zero,
      nonCashLease: pick(byCode('812002')) || zero,
      netOrdinary: pick(byLabel(/^net ordinary income$/i)) || zero,
      otherIncome: pick(byLabel(/^total\s*-\s*other income$/i)) || zero,
      gainLoss: pick(byCode('70100')) || zero,
      implementation: pick(byTotalCode('80100')) || zero,
      rentExpense: pick(byCode('80201')) || zero,
      interestTotal: pick(byTotalCode('80300')) || zero,
      lossExtinguish: pick(byCode('80304')) || zero,
      depreciation: pick(byCode('80400')) || zero,
      incomeTax: pick(byCode('80600')) || zero,
      otherExpense: pick(byLabel(/^total\s*-\s*other expense$/i)) || zero,
      netIncome: pick(byLabel(/^net income$/i)),
    };
    if (!v.revenue) throw new Error('Income Statement: could not find total income / revenues.');
    if (!v.netIncome) throw new Error('Income Statement: could not find Net Income.');

    // check: lines tie
    for (const k of ['py', 'cy']) {
      const ni = v.grossProfit[k] - v.opex[k] - v.ga[k] + v.otherIncome[k] - v.otherExpense[k];
      if (Math.abs(ni - v.netIncome[k]) > 1) warnings.push(`Income Statement (${k.toUpperCase()}): components do not add to Net Income (difference ${Math.round(ni - v.netIncome[k])}).`);
    }
    return { pyLabel, cyLabel, lines, v };
  }

  function recomputeTotals(lines) {
    // Fill missing "Total - XXXXX" lines by summing the GL lines between the header and the total.
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (!l.isTotal || (l.py !== null && l.cy !== null)) continue;
      const m = /^total\s*-\s*(.*)$/i.exec(l.label); if (!m) continue;
      const hdrIdx = lines.slice(0, i).map((x) => x.label).lastIndexOf(m[1]);
      if (hdrIdx < 0) continue;
      let py = 0, cy = 0;
      for (let j = hdrIdx + 1; j < i; j++) {
        const x = lines[j];
        if (x.isTotal || x.isHeader) continue;
        // skip lines nested inside a sub-total that is itself included
        py += x.py || 0; cy += x.cy || 0;
      }
      l.py = py; l.cy = cy; l.isHeader = false;
    }
  }

  function buildDataPL(wb) {
    const sh = findSheet(wb, [/^data_pl$/i]);
    if (!sh) return null;
    const out = {};
    for (let r = 1; r <= sh.maxRow; r++) {
      const key = sh.cells['A' + r];
      if (typeof key !== 'string' || !/^a/i.test(key)) continue;
      const g = (c) => num(sh.cells[c + r]) || 0;
      out[key] = { py: g('D') + g('F'), cy: g('E') + g('G') };
    }
    return out;
  }

  // ---------- Balance sheet ----------
  const BS_LINES = {
    cash: /^cash/i,
    ar: /^accounts receivable/i,
    inventory: /^inventory/i,
    prepaid: /^prepaid/i,
    totalCurrentAssets: /^total current assets/i,
    land: /^land$/i,
    buildings: /^buildings/i,
    equipment: /^equipment/i,
    accumDep: /accumulated depreciation/i,
    netPPE: /^net property/i,
    rou: /^right-of-use/i,
    deposits: /^deposits/i,
    totalAssets: /^total assets$/i,
    ap: /^accounts payable/i,
    creditCards: /^credit cards? payable/i,
    accrued: /^accrued/i,
    deferredRevenue: /^deferred revenue/i,
    leaseLiab: /^operating lease liab/i,
    debt: /^notes payable|long-term debt/i,
    totalLiabilities: /^total liabilities$/i,
    ownersCapital: /^owners'? capital/i,
    retainedEarnings: /^retained earnings/i,
    homeOffice: /^home office|intercompany funding/i,
    totalEquity: /^total equity$/i,
    totalLE: /^total liabilities (&|and) equity$/i,
  };
  function parseBalance(wb, warnings) {
    const sh = findSheet(wb, [/^balance sheet$/i, /balance/i]);
    if (!sh) throw new Error('Could not find a "Balance Sheet" tab.');
    // header row: two date-like cells
    let hdr = null, cols = [];
    for (let r = 1; r <= Math.min(20, sh.maxRow) && !hdr; r++) {
      const found = [];
      for (let c = 2; c <= sh.maxCol; c++) {
        const v = sh.cells[colName(c) + r];
        if ((typeof v === 'string' && /\d{1,2}\/\d{1,2}\/\d{4}/.test(v)) || (typeof v === 'number' && v > 30000 && v < 80000)) found.push(colName(c));
      }
      if (found.length >= 2) { hdr = r; cols = found.slice(0, 2); }
    }
    if (!hdr) throw new Error('Balance Sheet: could not find the two balance-sheet date columns.');
    const label = (c) => { const v = sh.cells[c + hdr]; return typeof v === 'number' ? excelDate(v) : String(v); };
    const out = { pyDate: label(cols[0]), cyDate: label(cols[1]), v: {} };
    const rows = rowsOf(sh);
    for (const [key, re] of Object.entries(BS_LINES)) {
      const row = rows.find((x) => x.r > hdr && re.test(x.label.trim()));
      if (!row) { out.v[key] = { py: 0, cy: 0 }; if (!/^total|netPPE/.test(key)) warnings.push(`Balance Sheet: line "${key}" not found, treated as 0.`); continue; }
      out.v[key] = { py: num(sh.cells[cols[0] + row.r]), cy: num(sh.cells[cols[1] + row.r]), r: row.r };
    }
    // Rebuild from Data_BS if values are missing
    const missing = Object.values(out.v).some((x) => x.py === null || x.cy === null);
    if (missing) rebuildBS(wb, out, warnings);
    const v = out.v;
    for (const k of ['py', 'cy']) {
      const ta = v.cash[k] + v.ar[k] + v.inventory[k] + v.prepaid[k] + v.land[k] + v.buildings[k] + v.equipment[k] + v.accumDep[k] + v.rou[k] + v.deposits[k];
      const tl = v.ap[k] + v.creditCards[k] + v.accrued[k] + v.deferredRevenue[k] + v.leaseLiab[k] + v.debt[k];
      const te = v.ownersCapital[k] + v.retainedEarnings[k] + v.homeOffice[k];
      if (v.totalAssets[k] == null) v.totalAssets[k] = ta;
      if (v.totalLiabilities[k] == null) v.totalLiabilities[k] = tl;
      if (v.totalEquity[k] == null) v.totalEquity[k] = te;
      if (Math.abs(ta - (tl + te)) > 1) warnings.push(`Balance Sheet (${k === 'py' ? out.pyDate : out.cyDate}): assets do not equal liabilities + equity (difference ${Math.round(ta - tl - te)}).`);
    }
    return out;
  }
  function rebuildBS(wb, out, warnings) {
    const d = findSheet(wb, [/^data_bs$/i]);
    const alloc = findSheet(wb, [/allocation/i]);
    if (!d) { warnings.push('Balance Sheet values are missing and no Data_BS tab was found.'); return; }
    // allocation % row: label contains "share of fixed assets"
    let pctPY = 0, pctCY = 0;
    if (alloc) for (let r = 1; r <= alloc.maxRow; r++) {
      if (/share of fixed assets/i.test(String(alloc.cells['A' + r] || ''))) {
        pctPY = num(alloc.cells['B' + r]);
        pctCY = num(alloc.cells['C' + r]);
        if (pctPY === null || pctCY === null) { // recompute site FA / total FA
          const rowOf = (re) => { for (let k = 1; k <= alloc.maxRow; k++) if (re.test(String(alloc.cells['A' + k] || ''))) return k; return null; };
          const s = rowOf(/site fixed assets, total/i), t = rowOf(/total fixed assets - all/i);
          pctPY = num(alloc.cells['B' + t]) ? num(alloc.cells['B' + s]) / num(alloc.cells['B' + t]) : 0;
          pctCY = num(alloc.cells['C' + t]) ? num(alloc.cells['C' + s]) / num(alloc.cells['C' + t]) : 0;
        }
      }
    }
    const sums = {};
    for (let r = 1; r <= d.maxRow; r++) {
      const line = d.cells['C' + r]; if (typeof line !== 'string') continue;
      const g = (c) => num(d.cells[c + r]) || 0;
      const k = norm(line);
      sums[k] = sums[k] || { py: 0, cy: 0 };
      sums[k].py += g('D') + g('F') * pctPY;
      sums[k].cy += g('E') + g('G') * pctCY;
    }
    const credit = new Set(['ap', 'creditCards', 'accrued', 'deferredRevenue', 'leaseLiab', 'debt', 'ownersCapital', 'retainedEarnings']);
    for (const [key, re] of Object.entries(BS_LINES)) {
      if (/^total|netPPE|homeOffice/.test(key)) continue;
      const hit = Object.keys(sums).find((s) => re.test(s));
      if (!hit) continue;
      const sign = credit.has(key) ? -1 : 1;
      out.v[key] = { py: sign * sums[hit].py, cy: sign * sums[hit].cy };
    }
    const v = out.v;
    for (const k of ['py', 'cy']) {
      const ta = v.cash[k] + v.ar[k] + v.inventory[k] + v.prepaid[k] + v.land[k] + v.buildings[k] + v.equipment[k] + v.accumDep[k] + v.rou[k] + v.deposits[k];
      const tl = v.ap[k] + v.creditCards[k] + v.accrued[k] + v.deferredRevenue[k] + v.leaseLiab[k] + v.debt[k];
      v.homeOffice[k] = ta - tl - v.ownersCapital[k] - v.retainedEarnings[k];
      v.totalAssets[k] = ta; v.totalLiabilities[k] = tl; v.totalEquity[k] = ta - tl;
    }
    warnings.push('Balance Sheet values were rebuilt from the hidden Data_BS tab and the fixed-asset allocation %.');
  }

  // ---------- Car counts ----------
  function parseCars(wb, warnings) {
    const sh = findSheet(wb, [/car counts/i, /passes/i]);
    if (!sh) { warnings.push('No "Car Counts & Passes" tab found; monthly charts are skipped.'); return { months: [] }; }
    let hdr = null; const col = {};
    for (let r = 1; r <= Math.min(15, sh.maxRow) && !hdr; r++) {
      if (norm(sh.cells['A' + r]) === 'month') {
        hdr = r;
        for (let c = 1; c <= sh.maxCol; c++) {
          const h = norm(sh.cells[colName(c) + r]);
          if (h === 'fiscal year') col.fy = colName(c);
          else if (h === 'site car count') col.siteCars = colName(c);
          else if (h === 'company car count') col.coCars = colName(c);
          else if (h === 'site unlimited passes') col.sitePasses = colName(c);
          else if (h === 'company unlimited passes') col.coPasses = colName(c);
        }
      }
    }
    if (!hdr) { warnings.push('Car Counts tab: header row "Month" not found.'); return { months: [] }; }
    const months = [];
    for (let r = hdr + 1; r <= sh.maxRow; r++) {
      const m = sh.cells['A' + r]; const fy = col.fy ? sh.cells[col.fy + r] : null;
      if (!m || !/^(py|cy)$/i.test(String(fy || ''))) continue;
      months.push({
        month: typeof m === 'number' ? excelDate(m, true) : String(m), fy: String(fy).toUpperCase(),
        siteCars: num(sh.cells[col.siteCars + r]) || 0, coCars: num(sh.cells[col.coCars + r]) || 0,
        sitePasses: num(sh.cells[col.sitePasses + r]) || 0, coPasses: num(sh.cells[col.coPasses + r]) || 0,
      });
    }
    return { months };
  }

  function colName(n) { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
  function excelDate(serial, monthOnly) {
    const d = new Date(Math.round((serial - 25569) * 86400 * 1000));
    const mm = d.getUTCMonth() + 1, dd = d.getUTCDate(), yy = d.getUTCFullYear();
    if (monthOnly) return d.toLocaleString('en-US', { month: 'short', timeZone: 'UTC' }) + ' ' + yy;
    return `${mm}/${dd}/${yy}`;
  }

  function extract(wb) {
    const warnings = [];
    if (Formula) {
      const filled = Formula.fillMissing(wb);
      if (filled > 0) warnings.push(`The workbook was saved without calculated values; ${filled} formula cells were calculated in the browser.`);
    }
    const titleSheet = findSheet(wb, [/^income statement$/i, /income/i]);
    const title = titleSheet ? String(titleSheet.cells.A1 || '').replace(/\s*-\s*income statement\s*$/i, '') : 'Site';
    const is = parseIncome(wb, warnings);
    const bs = parseBalance(wb, warnings);
    const cars = parseCars(wb, warnings);
    return { title, is, bs, cars, warnings };
  }

  return { extract };
});
