/*
 * Small formula evaluator. When a workbook was saved without calculated values
 * (for example by a script or a tool that does not recalculate), this computes
 * the missing results in the browser. It covers the functions the CleanCar
 * workbooks use: SUM, SUMIFS, AVERAGEIFS, COUNTIFS, IF, ABS, ROUND, MIN, MAX, IFERROR,
 * cell and range references (including other sheets), arithmetic and comparisons.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Formula = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  function colToNum(col) { let n = 0; for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }
  function numToCol(n) { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }

  // ---- tokenizer ----
  function tokenize(src) {
    const t = []; let i = 0;
    const isRefStart = /[A-Za-z$']/;
    while (i < src.length) {
      const c = src[i];
      if (c === ' ') { i++; continue; }
      if (c === '"') { let j = i + 1, s = ''; while (j < src.length) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; } t.push({ type: 'str', v: s }); i = j + 1; continue; }
      if (/[0-9.]/.test(c)) { const m = /^[0-9]*\.?[0-9]+(e[+-]?\d+)?/i.exec(src.slice(i)); t.push({ type: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
      if (c === "'" || /[A-Za-z_$]/.test(c)) {
        // sheet-qualified reference, plain reference, or function name
        const m = /^(?:'((?:[^']|'')+)'!|([A-Za-z0-9_.]+)!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![A-Za-z0-9_(])/.exec(src.slice(i));
        if (m) { t.push({ type: 'ref', sheet: m[1] ? m[1].replace(/''/g, "'") : m[2] || null, ref: m[3].replace(/\$/g, '') }); i += m[0].length; continue; }
        const f = /^([A-Za-z_][A-Za-z0-9_.]*)\s*\(/.exec(src.slice(i));
        if (f) { t.push({ type: 'fn', v: f[1].toUpperCase() }); i += f[0].length; continue; }
        const b = /^(TRUE|FALSE)\b/i.exec(src.slice(i));
        if (b) { t.push({ type: 'bool', v: b[1].toUpperCase() === 'TRUE' }); i += b[0].length; continue; }
        throw new Error('Unsupported token at: ' + src.slice(i, i + 20));
      }
      const two = src.slice(i, i + 2);
      if (['<=', '>=', '<>'].includes(two)) { t.push({ type: 'op', v: two }); i += 2; continue; }
      if ('+-*/^&=<>(),%'.includes(c)) { t.push({ type: 'op', v: c }); i++; continue; }
      throw new Error('Unexpected character ' + c);
    }
    return t;
  }

  // ---- parser (precedence climbing) ----
  function parse(tokens) {
    let p = 0;
    const peek = () => tokens[p]; const next = () => tokens[p++];
    const expect = (v) => { const x = next(); if (!x || x.v !== v) throw new Error('Expected ' + v); };
    const PREC = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
    function primary() {
      const x = next(); if (!x) throw new Error('Unexpected end');
      if (x.type === 'num' || x.type === 'str' || x.type === 'bool') return { k: 'lit', v: x.v };
      if (x.type === 'ref') return { k: 'ref', sheet: x.sheet, ref: x.ref };
      if (x.type === 'fn') { const args = []; if (peek() && peek().v === ')') { next(); return { k: 'fn', name: x.v, args }; } for (;;) { args.push(expr(0)); const s = next(); if (s.v === ')') break; if (s.v !== ',') throw new Error('Expected , or )'); } return { k: 'fn', name: x.v, args }; }
      if (x.v === '(') { const e = expr(0); expect(')'); return e; }
      if (x.v === '-') return { k: 'neg', e: unary() };
      if (x.v === '+') return unary();
      throw new Error('Unexpected ' + x.v);
    }
    function unary() { let e = primary(); while (peek() && peek().v === '%') { next(); e = { k: 'bin', op: '/', a: e, b: { k: 'lit', v: 100 } }; } return e; }
    function expr(min) {
      let a = unary();
      for (;;) { const o = peek(); if (!o || o.type !== 'op' || !(o.v in PREC) || PREC[o.v] < min) break; next(); const b = expr(PREC[o.v] + (o.v === '^' ? 0 : 1)); a = { k: 'bin', op: o.v, a, b }; }
      return a;
    }
    const e = expr(0); if (p < tokens.length) throw new Error('Trailing tokens'); return e;
  }

  // ---- evaluator ----
  function makeEvaluator(wb) {
    const cache = new Map(); const busy = new Set();
    function cell(sheet, ref) {
      const sh = wb.sheets[sheet]; if (!sh) return null;
      if (sh.cells[ref] !== undefined) return sh.cells[ref];
      const f = sh.formulas[ref]; if (!f) return null;
      const key = sheet + '!' + ref; if (cache.has(key)) return cache.get(key);
      if (busy.has(key)) return 0; busy.add(key);
      let v; try { v = evalNode(parse(tokenize(f.replace(/^=/, ''))), sheet); if (Array.isArray(v)) v = v[0]; } catch (e) { v = { error: e.message }; }
      busy.delete(key); cache.set(key, v); return v;
    }
    function range(sheet, ref) {
      const [a, b] = ref.split(':'); const ma = /^([A-Z]+)(\d+)$/.exec(a); const mb = /^([A-Z]+)(\d+)$/.exec(b || a);
      const c1 = colToNum(ma[1]), r1 = +ma[2], c2 = colToNum(mb[1]), r2 = +mb[2];
      const sh = wb.sheets[sheet]; const rMax = sh ? Math.min(r2, sh.maxRow) : r2;
      const out = []; for (let r = r1; r <= rMax; r++) for (let c = c1; c <= c2; c++) out.push(cell(sheet, numToCol(c) + r));
      if (rMax < r2) for (let r = rMax + 1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(null);
      return out;
    }
    const num = (v) => (typeof v === 'number' ? v : typeof v === 'boolean' ? +v : v == null || v === '' ? 0 : isFinite(+v) ? +v : 0);
    function crit(c) {
      const m = /^(<=|>=|<>|<|>|=)?(.*)$/.exec(String(c));
      const op = m[1] || '=', rhs = m[2];
      const isNum = rhs !== '' && isFinite(+rhs);
      return (v) => {
        if (isNum && typeof v === 'number') { const r = +rhs; return op === '=' ? v === r : op === '<>' ? v !== r : op === '<' ? v < r : op === '>' ? v > r : op === '<=' ? v <= r : v >= r; }
        const a = String(v == null ? '' : v).toLowerCase(), b = rhs.toLowerCase();
        if (op === '=') return a === b; if (op === '<>') return a !== b; return false;
      };
    }
    function evalNode(n, sheet) {
      switch (n.k) {
        case 'lit': return n.v;
        case 'ref': { const s = n.sheet || sheet; return n.ref.includes(':') ? range(s, n.ref) : cell(s, n.ref); }
        case 'neg': return -num(evalNode(n.e, sheet));
        case 'bin': {
          const a = evalNode(n.a, sheet), b = evalNode(n.b, sheet);
          switch (n.op) {
            case '+': return num(a) + num(b); case '-': return num(a) - num(b); case '*': return num(a) * num(b);
            case '/': return num(b) === 0 ? { error: '#DIV/0!' } : num(a) / num(b); case '^': return Math.pow(num(a), num(b));
            case '&': return String(a ?? '') + String(b ?? '');
            case '=': return typeof a === 'string' || typeof b === 'string' ? String(a ?? '').toLowerCase() === String(b ?? '').toLowerCase() : num(a) === num(b);
            case '<>': return typeof a === 'string' || typeof b === 'string' ? String(a ?? '').toLowerCase() !== String(b ?? '').toLowerCase() : num(a) !== num(b);
            case '<': return num(a) < num(b); case '>': return num(a) > num(b); case '<=': return num(a) <= num(b); case '>=': return num(a) >= num(b);
          }
          break;
        }
        case 'fn': {
          const A = n.args; const ev = (i) => evalNode(A[i], sheet);
          const flat = (v) => (Array.isArray(v) ? v : [v]);
          switch (n.name) {
            case 'SUM': return A.reduce((s, _, i) => s + flat(ev(i)).reduce((t, x) => t + (typeof x === 'number' ? x : 0), 0), 0);
            case 'MIN': return Math.min(...A.flatMap((_, i) => flat(ev(i)).filter((x) => typeof x === 'number')));
            case 'MAX': return Math.max(...A.flatMap((_, i) => flat(ev(i)).filter((x) => typeof x === 'number')));
            case 'ABS': return Math.abs(num(ev(0)));
            case 'ROUND': { const f = Math.pow(10, num(ev(1))); return Math.round(num(ev(0)) * f) / f; }
            case 'IF': { const c = ev(0); const t = c && !(c.error) && num(c) !== 0; return t ? (A[1] ? ev(1) : true) : (A[2] ? ev(2) : false); }
            case 'IFERROR': { const v = ev(0); return v && v.error ? ev(1) : v; }
            case 'SUMIFS': case 'AVERAGEIFS': case 'COUNTIFS': {
              const start = n.name === 'COUNTIFS' ? 0 : 1;
              const vals = n.name === 'COUNTIFS' ? null : flat(ev(0));
              const conds = []; for (let i = start; i < A.length; i += 2) conds.push([flat(ev(i)), crit(ev(i + 1))]);
              const len = vals ? vals.length : conds[0][0].length; let s = 0, c = 0;
              for (let j = 0; j < len; j++) if (conds.every(([rng, f]) => f(rng[j]))) { c++; if (vals) s += typeof vals[j] === 'number' ? vals[j] : 0; }
              return n.name === 'SUMIFS' ? s : n.name === 'COUNTIFS' ? c : c ? s / c : { error: '#DIV/0!' };
            }
            default: throw new Error('Unsupported function ' + n.name);
          }
        }
      }
      return null;
    }
    return { cell };
  }

  // Fill every formula cell that has no stored value. Returns the number filled.
  function fillMissing(wb) {
    const ev = makeEvaluator(wb); let filled = 0;
    for (const name of wb.order) {
      const sh = wb.sheets[name];
      for (const ref of Object.keys(sh.formulas)) {
        if (sh.cells[ref] !== undefined) continue;
        const v = ev.cell(name, ref);
        if (v !== null && !(v && v.error)) { sh.cells[ref] = v; filled++; }
      }
    }
    return filled;
  }

  return { tokenize, parse, makeEvaluator, fillMissing };
});
