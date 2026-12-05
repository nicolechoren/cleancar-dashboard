/*
 * Minimal, dependency-light .xlsx reader.
 * Runs entirely in the browser (or Node for tests). It unzips the workbook
 * with fflate and reads cell values, including the cached results of formulas.
 * Nothing is sent anywhere.
 *
 * Output: { sheets: { [name]: { state, cells: { "A1": value, ... }, formulas: { "A1": "..." }, maxRow, maxCol } }, order: [names] }
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('../lib/fflate.min.js'));
  else root.XlsxReader = factory(root.fflate);
})(typeof self !== 'undefined' ? self : this, function (fflate) {
  'use strict';

  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  function decode(s) {
    return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (m, e) => {
      if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
      return ENT[e];
    }).replace(/_x([0-9A-Fa-f]{4})_/g, (m, h) => String.fromCharCode(parseInt(h, 16)));
  }
  function attr(tag, name) {
    const m = new RegExp('\\s' + name + '="([^"]*)"').exec(tag);
    return m ? decode(m[1]) : null;
  }
  function textOf(xml) {
    // concatenate all <t> nodes (handles rich-text runs)
    let out = '';
    const re = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>|<t(?:\s[^>]*)?\/>/g;
    let m;
    while ((m = re.exec(xml))) out += m[1] ? decode(m[1]) : '';
    return out;
  }
  function colToNum(col) {
    let n = 0;
    for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function numToCol(n) {
    let s = '';
    while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function resolvePath(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/'); parts.pop();
    for (const seg of target.split('/')) {
      if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg);
    }
    return parts.join('/');
  }

  function read(arrayBuffer) {
    const files = fflate.unzipSync(new Uint8Array(arrayBuffer));
    const td = new TextDecoder('utf-8');
    const get = (p) => (files[p] ? td.decode(files[p]) : null);

    const wbXml = get('xl/workbook.xml');
    if (!wbXml) throw new Error('This file is not an Excel .xlsx workbook.');
    const relsXml = get('xl/_rels/workbook.xml.rels') || '';
    const rels = {};
    (relsXml.match(/<Relationship\b[^>]*>/g) || []).forEach((t) => { rels[attr(t, 'Id')] = attr(t, 'Target'); });

    const shared = [];
    const ssXml = get('xl/sharedStrings.xml');
    if (ssXml) {
      const re = /<si>([\s\S]*?)<\/si>|<si\/>/g; let m;
      while ((m = re.exec(ssXml))) shared.push(m[1] ? textOf(m[1]) : '');
    }

    const out = { sheets: {}, order: [] };
    (wbXml.match(/<sheet\b[^>]*\/?>/g) || []).forEach((t) => {
      const name = attr(t, 'name');
      const state = attr(t, 'state') || 'visible';
      const rid = attr(t, 'r:id');
      const path = resolvePath('xl/workbook.xml', rels[rid] || '');
      const xml = get(path);
      const sheet = { state, cells: {}, formulas: {}, maxRow: 0, maxCol: 0 };
      if (xml) {
        const cre = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let m;
        while ((m = cre.exec(xml))) {
          const head = m[1]; const body = m[2] || '';
          const ref = attr(' ' + head, 'r'); if (!ref) continue;
          const type = attr(' ' + head, 't');
          const f = /<f(?:\s[^>]*)?>([\s\S]*?)<\/f>/.exec(body);
          if (f) sheet.formulas[ref] = decode(f[1]);
          const v = /<v>([\s\S]*?)<\/v>/.exec(body);
          let val = null;
          if (type === 'inlineStr') val = textOf(body);
          else if (v && v[1] !== '') {
            const raw = decode(v[1]);
            if (type === 's') val = shared[parseInt(raw, 10)];
            else if (type === 'str') val = raw;
            else if (type === 'b') val = raw === '1';
            else if (type === 'e') val = { error: raw };
            else { const n = Number(raw); val = Number.isFinite(n) ? n : raw; }
          }
          if (val !== null && val !== '') sheet.cells[ref] = val;
          const rm = /^([A-Z]+)(\d+)$/.exec(ref);
          if (rm) { sheet.maxRow = Math.max(sheet.maxRow, +rm[2]); sheet.maxCol = Math.max(sheet.maxCol, colToNum(rm[1])); }
        }
      }
      out.sheets[name] = sheet; out.order.push(name);
    });
    return out;
  }

  return { read, colToNum, numToCol };
});
