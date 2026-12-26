/*
 * SheetShock engine.
 *
 * Idea: a number that matters should move something. So we change every number
 * in a workbook, recalculate, and record which formulas moved. A number whose
 * neighbours move a total, but which does not move it itself, gets reported.
 *
 * No page code in here, so the same file runs in the browser and in Node tests.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(
      require('./hyperformula.full.min.js'),
      require('./xlsx.full.min.js'),
      require('./fflate.js')
    );
  } else {
    root.SheetShock = factory(root.HyperFormula, root.XLSX, root.fflate);
  }
})(typeof self !== 'undefined' ? self : this, function (HFModule, XLSX, fflate) {
  'use strict';

  const HyperFormula = HFModule.HyperFormula || HFModule;
  const MAX_CELLS = 200000;
  const MAX_INPUTS = 4000;

  /* ---------- small helpers ---------- */

  const key = (s, r, c) => s + ':' + r + ':' + c;
  const unkey = (k) => k.split(':').map(Number);
  const colName = (c) => XLSX.utils.encode_col(c);
  const a1 = (r, c) => colName(c) + (r + 1);

  // "40,000", "₹ 1,200.50" or "18%" typed as text. Codes like 007 and phone numbers are left alone.
  function textToNumber(text) {
    const t = String(text).replace(/[\u00a0\s]/g, '').replace(/^'/, '');
    if (!/^[-+]?[₹$€£]?[-+]?(\d{1,3}(,\d{2,3})+|\d+)(\.\d+)?%?$/.test(t)) return null;
    const digits = t.replace(/[^\d.]/g, '');
    if (/^0\d/.test(digits)) return null;
    if (/^\d{10,}$/.test(digits)) return null;
    const n = parseFloat(t.replace(/[₹$€£,%+]/g, ''));
    return t.endsWith('%') ? n / 100 : n;
  }

  /* ---------- reading references out of formula text ---------- */

  const SHEET = "(?:'(?:[^']|'')+'|[^\\s'!(),+\\-*/&=<>^:\"{};]+)!";
  const REF = new RegExp(
    '"(?:[^"]|"")*"' +
      '|(?<![\\w.$])(' + SHEET + ')?(?:' +
      '(\\$?)([A-Za-z]{1,3})(\\$?)(\\d{1,7})(?::(\\$?)([A-Za-z]{1,3})(\\$?)(\\d{1,7}))?' +
      '|(\\$?)([A-Za-z]{1,3}):(\\$?)([A-Za-z]{1,3})' +
      ')(?![\\w(.!])',
    'g'
  );

  function readRefs(formula) {
    const out = [];
    let m;
    REF.lastIndex = 0;
    while ((m = REF.exec(formula))) {
      if (m[0][0] === '"') continue;
      const ref = { at: m.index, text: m[0], sheet: m[1] || '' };
      if (m[11]) {
        Object.assign(ref, { whole: true, range: true, r1: 0, r2: 1048575,
          c1: XLSX.utils.decode_col(m[11].toUpperCase()), c2: XLSX.utils.decode_col(m[13].toUpperCase()) });
      } else {
        Object.assign(ref, { ca1: m[2], c1: XLSX.utils.decode_col(m[3].toUpperCase()), ra1: m[4], r1: +m[5] - 1, range: !!m[7] });
        if (ref.range) Object.assign(ref, { ca2: m[6], c2: XLSX.utils.decode_col(m[7].toUpperCase()), ra2: m[8], r2: +m[9] - 1 });
        else Object.assign(ref, { c2: ref.c1, r2: ref.r1 });
      }
      out.push(ref);
    }
    return out;
  }

  function refText(ref) {
    const one = (ca, c, ra, r) => ca + colName(c) + ra + (r + 1);
    return ref.sheet + one(ref.ca1, ref.c1, ref.ra1, ref.r1) + (ref.range ? ':' + one(ref.ca2, ref.c2, ref.ra2, ref.r2) : '');
  }

  // Rewrites refs from the end so earlier positions stay valid. edit() returns new text or null.
  function rewriteRefs(formula, edit) {
    let out = formula;
    for (const ref of readRefs(formula).reverse()) {
      const next = edit(Object.assign({}, ref));
      if (next != null) out = out.slice(0, ref.at) + next + out.slice(ref.at + ref.text.length);
    }
    return out;
  }

  // Same thing Excel does when you copy a formula to another cell.
  function shiftFormula(formula, dr, dc) {
    let ok = true;
    const text = rewriteRefs(formula, (ref) => {
      if (ref.whole) return null;
      if (!ref.ca1) ref.c1 += dc;
      if (!ref.ra1) ref.r1 += dr;
      if (ref.range && !ref.ca2) ref.c2 += dc;
      if (ref.range && !ref.ra2) ref.r2 += dr;
      if (ref.r1 < 0 || ref.c1 < 0) ok = false;
      return refText(ref);
    });
    return ok ? text : null;
  }

  /* ---------- reading the file ---------- */

  const unxml = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&amp;/g, '&');
  const attr = (tag, name) => { const m = new RegExp('(?:^|\\s)' + name + '="([^"]*)"').exec(tag); return m ? unxml(m[1]) : null; };

  function resolvePath(base, target) {
    if (target[0] === '/') return target.slice(1);
    const parts = base.split('/').slice(0, -1);
    for (const p of target.split('/')) { if (p === '..') parts.pop(); else if (p !== '.') parts.push(p); }
    return parts.join('/');
  }

  function relations(files, path) {
    const i = path.lastIndexOf('/');
    const rels = files[path.slice(0, i) + '/_rels' + path.slice(i) + '.rels'];
    const out = {};
    if (rels) for (const m of fflate.strFromU8(rels).matchAll(/<(?:\w+:)?Relationship\s([^>]*)>/g)) {
      out[attr(m[1], 'Id')] = { type: attr(m[1], 'Type') || '', path: resolvePath(path, attr(m[1], 'Target') || '') };
    }
    return out;
  }

  // sheet name -> path of its XML inside the .xlsx
  function sheetPaths(files) {
    const rels = relations(files, 'xl/workbook.xml');
    const out = {};
    const xml = files['xl/workbook.xml'] ? fflate.strFromU8(files['xl/workbook.xml']) : '';
    for (const m of xml.matchAll(/<(?:\w+:)?sheet\s([^>]*)>/g)) {
      const rel = rels[attr(m[1], 'r:id') || (/\w+:id="([^"]*)"/.exec(m[1]) || [])[1]];
      if (rel) out[attr(m[1], 'name')] = rel.path;
    }
    return out;
  }

  // Excel tables, so Table1[Amount] can be turned into a normal range.
  function readTables(files, paths) {
    const tables = {};
    for (const [sheet, path] of Object.entries(paths)) {
      for (const rel of Object.values(relations(files, path))) {
        if (!/\/table$/.test(rel.type) || !files[rel.path]) continue;
        const xml = fflate.strFromU8(files[rel.path]);
        const tag = (/<(?:\w+:)?table\s([^>]*)>/.exec(xml) || [])[1];
        if (!tag) continue;
        const box = XLSX.utils.decode_range(attr(tag, 'ref'));
        const head = attr(tag, 'headerRowCount') === '0' ? 0 : 1;
        const foot = +(attr(tag, 'totalsRowCount') || 0);
        const cols = [...xml.matchAll(/<(?:\w+:)?tableColumn\s([^>]*)>/g)].map((m) => attr(m[1], 'name').toLowerCase());
        tables[(attr(tag, 'displayName') || attr(tag, 'name')).toLowerCase()] =
          { sheet, c1: box.s.c, c2: box.e.c, r1: box.s.r + head, r2: box.e.r - foot, top: box.s.r, bottom: box.e.r, cols };
      }
    }
    return tables;
  }

  function expandTables(formula, tables, sheet, r, c) {
    if (formula.indexOf('[') < 0) return formula;
    const quote = (n) => "'" + n.replace(/'/g, "''") + "'!";
    const here = Object.keys(tables).find((n) => { const t = tables[n]; return t.sheet === sheet && c >= t.c1 && c <= t.c2 && r >= t.top && r <= t.bottom; });
    const make = (name, col1, col2, row) => {
      const t = tables[(name || here || '').toLowerCase()];
      if (!t) return null;
      const i = t.cols.indexOf(col1.toLowerCase()), j = t.cols.indexOf((col2 || col1).toLowerCase());
      if (i < 0 || j < 0) return null;
      const [r1, r2] = row ? [r, r] : [t.r1, t.r2];
      const from = '$' + colName(t.c1 + i) + '$' + (r1 + 1), to = '$' + colName(t.c1 + j) + '$' + (r2 + 1);
      return (t.sheet === sheet ? '' : quote(t.sheet)) + (from === to ? from : from + ':' + to);
    };
    const N = '([A-Za-z_\\\\][\\w.]*)?', C = '([^\\[\\]#@]+)';
    return formula
      .replace(new RegExp(N + '\\[\\[#This Row\\],\\[' + C + '\\](?::\\[' + C + '\\])?\\]', 'gi'), (m, n, x, y) => make(n, x, y, true) || m)
      .replace(new RegExp(N + '\\[@(?:\\[' + C + '\\]|' + C + ')\\]', 'g'), (m, n, x, y) => make(n, x || y, null, true) || m)
      .replace(new RegExp(N + '\\[\\[' + C + '\\]:\\[' + C + '\\]\\]', 'g'), (m, n, x, y) => make(n, x, y) || m)
      .replace(new RegExp(N + '\\[' + C + '\\]', 'g'), (m, n, x) => make(n, x) || m);
  }

  function readWorkbook(data, fileName) {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error('This is an old .xls file or it has a password. Open it in Excel, save it as .xlsx without a password, then try again.');
      throw new Error('This is not an Excel workbook. SheetShock needs an .xlsx file, because formats like .csv do not keep formulas.');
    }
    let files, wb;
    try {
      files = fflate.unzipSync(bytes);
      wb = XLSX.read(bytes, { type: 'array', cellFormula: true, cellNF: true, cellText: true, xlfn: true, sheetStubs: true });
    } catch (e) {
      throw new Error('This file could not be read. It may be damaged. Open it in Excel, save a fresh .xlsx copy, then try again.');
    }
    if (!files['xl/workbook.xml']) throw new Error('This is not an .xlsx workbook. Save it from Excel or Google Sheets as .xlsx, then try again.');
    const paths = sheetPaths(files);
    const tables = readTables(files, paths);
    const sheets = [];
    let total = 0, formulas = 0;
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      const grid = [];
      let cols = 0;
      for (const ref of Object.keys(ws)) {
        if (ref[0] === '!') continue;
        const cell = ws[ref];
        if ((cell.v === undefined || cell.t === 'z') && !cell.f) continue;
        const { r, c } = XLSX.utils.decode_cell(ref);
        if (++total > MAX_CELLS) throw new Error('This workbook has more than 200,000 filled cells, which is too big to test in a browser.');
        const out = { t: cell.t, v: cell.v, w: cell.w, z: cell.z };
        if (cell.f) {
          formulas++;
          out.raw = cell.f;
          out.f = expandTables(cell.f, tables, name, r, c);
          if (cell.F) out.array = cell.F;
        }
        (grid[r] = grid[r] || [])[c] = out;
        cols = Math.max(cols, c + 1);
      }
      for (let r = 0; r < grid.length; r++) grid[r] = grid[r] || [];
      const hidden = ((wb.Workbook && wb.Workbook.Sheets) || []).find((x) => x.name === name);
      sheets.push({ name, path: paths[name], grid, rows: grid.length, cols, widths: ws['!cols'] || [], hidden: !!(hidden && hidden.Hidden) });
    }
    if (!formulas) throw new Error('There are no formulas in this workbook, so there is nothing to test. Try a file that has totals or other calculations.');
    const names = ((wb.Workbook && wb.Workbook.Names) || []).filter((n) => n.Name && n.Ref && !/^_xlnm/.test(n.Name));
    return { fileName: fileName || 'workbook.xlsx', bytes, sheets, names, formulas };
  }

  /* ---------- the crash test ---------- */

  class Tester {
    constructor(model) {
      this.model = model;
      const data = {};
      for (const sh of model.sheets) {
        data[sh.name] = sh.grid.map((row) => Array.from({ length: row.length }, (_, c) => this.toEngine(row[c])));
      }
      const names = [];
      for (const n of model.names) {
        names.push({ name: n.Name, expression: '=' + n.Ref.replace(/^=/, ''), scope: n.Sheet });
      }
      this.hf = HyperFormula.buildFromSheets(data, {
        licenseKey: 'gpl-v3', evaluateNullToZero: true, leapYear1900: true,
        nullDate: { year: 1899, month: 12, day: 31 }, precisionRounding: 10,
        maxRows: 1048576, maxColumns: 16384,
      });
      this.sid = model.sheets.map((s) => this.hf.getSheetId(s.name));
      this.back = {};
      this.sid.forEach((id, i) => (this.back[id] = i));
      for (const n of names) {
        try { this.hf.addNamedExpression(n.name, n.expression, n.scope === undefined ? undefined : this.sid[n.scope]); } catch (e) { /* formulas using it are reported as not testable */ }
      }
      this.closureMemo = new Map();
      this.collect();
    }

    toEngine(cell) {
      if (!cell) return null;
      if (cell.f) {
        if (cell.array && cell.array.indexOf(':') > 0) {
          const box = XLSX.utils.decode_range(cell.array);
          if (box.s.r !== box.e.r || box.s.c !== box.e.c) return cell.v === undefined ? null : typeof cell.v === 'string' ? "'" + cell.v : cell.v;
        }
        const f = cell.f.replace(/_xlfn\.|_xlws\./g, '');
        return cell.array ? '=ARRAYFORMULA(' + f + ')' : '=' + f;
      }
      if (cell.t === 'e') return cell.w || '#N/A';
      if (typeof cell.v === 'string') return "'" + cell.v;
      return cell.v;
    }

    cell(k) { const [s, r, c] = unkey(k); const row = this.model.sheets[s] && this.model.sheets[s].grid[r]; return row && row[c]; }
    addr(k) { const [s, r, c] = unkey(k); return { sheet: this.sid[s], row: r, col: c }; }
    value(k) { return this.hf.getCellValue(this.addr(k)); }
    set(k, v) { return this.hf.setCellContents(this.addr(k), [[v]]); }
    ref(k, from) {
      const [s, r, c] = unkey(k);
      return (from !== undefined && from !== s ? this.model.sheets[s].name + '!' : '') + a1(r, c);
    }

    collect() {
      this.inputs = []; this.formulas = []; this.refs = new Map(); this.untested = new Set(); this.unsure = [];
      this.model.sheets.forEach((sh, s) => sh.grid.forEach((row, r) => row.forEach((cell, c) => {
        if (!cell) return;
        const k = key(s, r, c);
        if (cell.f) {
          this.formulas.push(k);
          this.refs.set(k, readRefs(cell.f).map((ref) => Object.assign(ref, { s: this.sheetOf(ref.sheet, s) })).filter((x) => x.s >= 0));
        } else if (cell.t === 'n' && typeof cell.v === 'number') {
          if (cell.z && XLSX.SSF.is_date(cell.z)) return;
          this.inputs.push({ k, v: cell.v });
        } else if (cell.t === 's' || cell.t === 'str') {
          const n = textToNumber(cell.v);
          if (n !== null) this.inputs.push({ k, v: n, text: true });
        }
      })));
      this.tooMany = this.inputs.length > MAX_INPUTS;
      this.verify();
    }

    sheetOf(prefix, own) {
      if (!prefix) return own;
      const name = prefix.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase();
      return this.model.sheets.findIndex((x) => x.name.toLowerCase() === name);
    }

    // Trust check: does our recalculation agree with the results saved in the file?
    verify() {
      const spare = { sheet: this.sid[0], row: this.model.sheets[0].rows + 5, col: this.model.sheets[0].cols + 5 };
      const noise = new Set();
      for (let i = 0; i < 2; i++) for (const ch of this.hf.setCellContents(spare, [[i + 1]])) if (ch.address) noise.add(this.keyOf(ch.address));
      this.hf.setCellContents(spare, [[null]]);
      this.matched = 0;
      for (const k of this.formulas) {
        const cell = this.cell(k), got = this.value(k), isErr = got && typeof got === 'object';
        if (noise.has(k)) { this.untested.add(k); this.unsure.push({ k, why: 'changes by itself on every recalculation' }); continue; }
        if (cell.v === undefined || (cell.t === 'z')) {
          if (isErr && /NAME|ERROR/.test(got.type)) { this.untested.add(k); this.unsure.push({ k, why: 'uses a feature SheetShock cannot recalculate' }); }
          continue;
        }
        let same;
        if (cell.t === 'e') same = isErr;
        else if (isErr) same = false;
        else if (typeof cell.v === 'number') same = Math.abs(Number(got) - cell.v) <= 1e-6 * Math.max(1, Math.abs(cell.v));
        else if (typeof cell.v === 'boolean') same = got === cell.v;
        else same = String(got == null ? '' : got) === String(cell.v);
        const volatile = /\b(TODAY|NOW|RAND|RANDBETWEEN)\(/i.test(cell.f);
        if (same) this.matched++;
        else if (volatile) { this.untested.add(k); this.unsure.push({ k, why: 'changes by itself on every recalculation' }); }
        else { this.untested.add(k); this.unsure.push({ k, why: isErr ? 'uses a feature SheetShock cannot recalculate' : 'our result does not match the one saved in the file' }); }
      }
    }

    keyOf(a) { return key(this.back[a.sheet], a.row, a.col); }

    // Changes one number several ways and returns every formula that moved.
    shock(input) {
      const { k, v, text } = input;
      const moved = new Set();
      const scale = Math.max(Math.abs(v), 1);
      const note = (changes) => { for (const ch of changes) { if (!ch.address) continue; const kk = this.keyOf(ch.address); if (kk !== k && this.refs.has(kk)) moved.add(kk); } };
      for (const n of [v * 1.1 + 1, v + scale * 1000, -(scale * 1000), 0]) note(this.set(k, text ? "'" + n : n));
      note(this.set(k, this.toEngine(this.cell(k))));
      return moved;
    }

    // Everything downstream of a cell according to the formulas, whether or not it moved.
    downstream(k) {
      if (this.closureMemo.has(k)) return this.closureMemo.get(k);
      const seen = new Set(), queue = [this.addr(k)];
      while (queue.length) {
        let deps = [];
        try { deps = this.hf.getCellDependents(queue.pop()); } catch (e) { deps = []; }
        for (const d of deps) {
          if (d.start) { queue.push(d); continue; }
          const kk = this.keyOf(d);
          if (!seen.has(kk)) { seen.add(kk); queue.push(d); }
        }
      }
      this.closureMemo.set(k, seen);
      return seen;
    }

    run() {
      this.reach = new Map();
      this.byKey = new Map(this.inputs.map((i) => [i.k, i]));
      if (this.tooMany) throw new Error('This workbook has ' + this.inputs.length.toLocaleString() + ' typed numbers. SheetShock can test up to ' + MAX_INPUTS.toLocaleString() + ' at a time, so try a smaller file.');
      for (const i of this.inputs) this.reach.set(i.k, this.shock(i));
      const flagged = this.findIgnored();
      this.findings = this.explain(flagged);
      this.quiet = this.inputs.filter((i) => !this.reach.get(i.k).size && !flagged.some((f) => f.k === i.k)).map((i) => i.k);
      this.combine();
      return this;
    }

    /* ---- comparing each number with its neighbours ---- */

    groups() {
      const out = [];
      this.model.sheets.forEach((sh, s) => {
        const scan = (outer, inner, at) => {
          for (let i = 0; i < outer; i++) {
            let run = [], gap = 0;
            const close = () => { if (run.length >= 3) out.push({ s, line: at === 'col' ? 'row' : 'col', members: run }); run = []; gap = 0; };
            for (let j = 0; j < inner; j++) {
              const k = at === 'col' ? key(s, j, i) : key(s, i, j);
              if (this.byKey.has(k)) { run.push(k); gap = 0; continue; }
              const cell = this.cell(k);
              if (cell && cell.f) {
                gap = 0;
                if (run.filter((m) => this.reach.get(m).has(k)).length >= 2) close();
              } else if (++gap > 1) close();
            }
            close();
          }
        };
        scan(sh.cols, sh.rows, 'col');
        scan(sh.rows, sh.cols, 'row');
      });
      return out;
    }

    isConditional(k) { return /\b(SUMIFS?|COUNTIFS?|AVERAGEIFS?|MAXIFS|MINIFS|SUMPRODUCT|FILTER|[VHX]?LOOKUP|INDEX|MATCH|IF|IFS|CHOOSE|OFFSET|INDIRECT)\(/i.test(this.cell(k).f); }

    // How many members of the group reach this formula through their own separate cells?
    // Two rows of a list do. Two settings that both feed the same results do not.
    covers(k, group) {
      const cell = this.cell(k);
      const refs = this.refs.get(k);
      const plainSum = refs.length > 2 && !/[*/^&<>=]/.test(rewriteRefs(cell.f, () => '')) && !/[A-Z]\(/i.test(cell.f);
      const used = refs.filter((x) => x.range || plainSum);
      if (!used.length) return 0;
      const taken = new Set();
      let separate = 0;
      const inside = (kk) => { const [s, r, c] = unkey(kk); return used.some((x) => x.s === s && r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2); };
      for (const m of group.members) {
        const own = inside(m) ? [m] : [...this.reach.get(m)].filter((f) => f !== k && inside(f));
        if (!own.length || own.some((x) => taken.has(x))) continue;
        own.forEach((x) => taken.add(x));
        separate++;
      }
      return separate;
    }

    // A total sitting right under (or right of) the numbers it adds up.
    sitsAfter(k, group) {
      const [s, r, c] = unkey(k);
      if (this.isConditional(k) || s !== group.s) return false;
      return this.refs.get(k).some((x) => x.range && !x.whole && x.s === s &&
        (group.line === 'row' ? x.c1 === c && x.c2 === c && x.r2 < r : x.r1 === r && x.r2 === r && x.c2 < c));
    }

    // A weight, rate or other setting changes the results of other lines, so it is not a list item.
    isSetting(k, group) {
      const pos = group.line === 'row' ? 1 : 2, own = unkey(k)[pos];
      const lines = new Set(group.members.map((m) => unkey(m)[pos]));
      const touched = new Set();
      for (const f of this.reach.get(k)) { const p = unkey(f); if (p[0] === group.s && p[pos] !== own && lines.has(p[pos])) touched.add(p[pos]); }
      return touched.size >= 2;
    }

    // Years, serial numbers and ID columns sit next to real data but are not meant to be added up.
    isLabelLine(k, group, target) {
      const [s, r, c] = unkey(k), sh = this.model.sheets[s], byRow = group.line === 'row';
      const first = group.members.find((m) => this.reach.get(m).has(target));
      const own = byRow ? r : c, firstLine = unkey(first)[byRow ? 1 : 2];
      if (own > firstLine) return false;
      const mates = [];
      for (let j = 0; j < (byRow ? sh.cols : sh.rows); j++) {
        const m = byRow ? key(s, r, j) : key(s, j, c), input = this.byKey.get(m);
        if (input && !input.text) { if (this.reach.get(m).size) return false; mates.push(input.v); }
      }
      if (!mates.length) return false;
      const whole = mates.every(Number.isInteger);
      if (whole && mates.every((v) => v >= 1900 && v <= 2100)) return true;
      if (whole && mates.length > 1 && mates.every((v, i) => !i || v === mates[i - 1] + 1)) return true;
      if (byRow) return false;
      // A leading column such as "Store ID" beside month columns.
      const period = (col) => {
        let top = null;
        for (let i = unkey(first)[1] - 1; i >= 0 && sh.grid[i][col]; i--) {
          top = sh.grid[i][col];
          if (!this.byKey.has(key(s, i, col))) break; // reached the heading
        }
        if (!top) return false;
        return top.t === 'n' || /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|q[1-4]|h[12]|week|wk|day|month|year|fy|mon|tue|wed|thu|fri|sat|sun|\d)/i.test(String(top.v).trim());
      };
      return !(period(c) && period(firstLine));
    }

    isCategoryTotal(k) { return /\b(SUMIFS?|AVERAGEIFS?)\(/i.test(this.cell(k).f) && !this.untested.has(k); }

    // Nearly every line lands in some category total, but this one lands in none.
    missedCategories(k, group, counts) {
      const pos = group.line === 'row' ? 1 : 2, own = unkey(k)[pos], n = group.members.length;
      const family = [...counts.keys()].filter((f) => this.isCategoryTotal(f) && this.refs.get(f).some((q) => q.range && q.s === group.s &&
        (group.line === 'row' ? own >= q.r1 && own <= q.r2 : own >= q.c1 && own <= q.c2)));
      const landed = group.members.filter((m) => family.some((f) => this.reach.get(m).has(f))).length;
      if (family.length < 2 || n < 4 || landed < 0.8 * n) return [];
      return family.map((f) => ({ f, cnt: counts.get(f) }));
    }

    findIgnored() {
      const flagged = [];
      for (const g of this.groups()) {
        const counts = new Map();
        for (const m of g.members) for (const f of this.reach.get(m)) counts.set(f, (counts.get(f) || 0) + 1);
        const n = g.members.length;
        const totals = [...counts].filter(([f, cnt]) => cnt >= 2 && cnt < n && !this.untested.has(f))
          .map(([f, cnt]) => ({ f, cnt, after: this.sitsAfter(f, g), cover: this.covers(f, g) })).filter((t) => t.cover >= 2);
        if (!totals.length && ![...counts.keys()].some((f) => this.isCategoryTotal(f))) continue;
        const coverMemo = new Map();
        const cover = (f) => { if (!coverMemo.has(f)) coverMemo.set(f, this.covers(f, g)); return coverMemo.get(f); };
        for (const m of g.members) {
          const reach = this.reach.get(m);
          const missed = totals.filter((t) => !reach.has(t.f));
          const countedElsewhere = [...reach].some((f) => cover(f) >= 2);
          const hits = countedElsewhere
            ? missed.filter((t) => !this.isConditional(t.f) && (t.cnt >= 0.8 * n && t.cnt >= 4 || t.after && t.cnt >= 0.5 * n))
            : missed.filter((t) => t.cnt >= 0.5 * n || t.after);
          if (!hits.length && !countedElsewhere) hits.push(...this.missedCategories(m, g, counts));
          if (!hits.length || this.isSetting(m, g) || this.isLabelLine(m, g, hits[0].f)) continue;
          const down = this.downstream(m);
          if ([...down].some((d) => this.untested.has(d))) continue;
          // Report the first total in the chain, not the ones that depend on it.
          hits.sort((a, b) => this.isConditional(a.f) - this.isConditional(b.f) || (this.downstream(b.f).size - this.downstream(a.f).size) || b.cnt - a.cnt);
          flagged.push({ k: m, group: g, target: hits[0].f });
        }
      }
      return flagged;
    }

    /* ---- working out why, and proving a fix ---- */

    // Groups the ignored numbers by their cause, so one mistake gives one entry in the report.
    explain(flagged) {
      const found = new Map();
      for (const x of flagged) {
        const d = this.diagnose(x);
        const id = d.kind + '|' + (d.kind === 'range' ? d.at : (d.at || x.target + '|') + this.lineOf(x));
        if (!found.has(id)) found.set(id, Object.assign(d, { cells: [], target: x.target, group: x.group }));
        const f = found.get(id);
        if (!f.cells.includes(x.k)) f.cells.push(x.k);
      }
      let list = [...found.values()];
      // One root cause per line: drop "unknown" entries that a proven cause already covers.
      const known = new Set(list.filter((f) => f.kind !== 'unknown').flatMap((f) => f.cells));
      list = list.filter((f) => f.kind !== 'unknown' || f.cells.some((c) => !known.has(c)));
      for (const f of list) this.prove(f);
      const rank = { range: 0, typed: 1, text: 2, category: 3, unknown: 4 };
      return list.sort((a, b) => rank[a.kind] - rank[b.kind]);
    }

    lineOf(x) { const [s, r, c] = unkey(x.k); return s + (x.group.line === 'row' ? 'r' + r : 'c' + c); }

    diagnose(x) {
      const g = x.group, [s, r, c] = unkey(x.k), byRow = g.line === 'row';
      const peers = g.members.filter((m) => this.reach.get(m).has(x.target));
      const line = (kk) => { const [, rr, cc] = unkey(kk); return byRow ? rr : cc; };
      const own = line(x.k);
      const onLine = (sheet, ln, pos) => byRow ? key(sheet, ln, pos) : key(sheet, pos, ln);

      // 1. A typed number sitting where the neighbours have a formula.
      const spots = new Map();
      for (const p of peers) for (const f of this.reach.get(p)) {
        const [fs, fr, fc] = unkey(f);
        if (fs === s && (byRow ? fr : fc) === line(p)) { const pos = byRow ? fc : fr; spots.set(pos, (spots.get(pos) || []).concat(p)); }
      }
      for (const [pos, who] of spots) {
        const kk = onLine(s, own, pos), cell = this.cell(kk);
        if (kk === x.k || !cell || cell.f || who.length < Math.max(2, peers.length / 2)) continue;
        if (!this.byKey.has(kk)) continue;
        const near = who.slice().sort((p, q) => Math.abs(line(p) - own) - Math.abs(line(q) - own))[0];
        const model = this.cell(onLine(s, line(near), pos));
        const f = shiftFormula(model.f, byRow ? own - line(near) : 0, byRow ? 0 : own - line(near));
        return { kind: 'typed', at: kk, tries: f ? [[{ k: kk, f }]] : [] };
      }

      // 2. The number is stored as text.
      const input = this.byKey.get(x.k);
      if (input.text) return { kind: 'text', at: x.k, tries: [[{ k: x.k, v: input.v }]] };

      // Formulas that pick up the neighbours directly and lead to the missed total.
      const direct = new Set();
      for (const p of peers) for (const f of this.reach.get(p)) if (f === x.target || this.downstream(f).has(x.target)) direct.add(f);
      const picks = [];
      for (const f of direct) for (const ref of this.refs.get(f)) {
        if (!ref.range || ref.whole || ref.s !== s) continue;
        const lo = byRow ? ref.r1 : ref.c1, hi = byRow ? ref.r2 : ref.c2, a = byRow ? ref.c1 : ref.r1, b = byRow ? ref.c2 : ref.r2;
        if (hi === lo || a !== b) continue;
        const carried = peers.filter((p) => line(p) >= lo && line(p) <= hi && (onLine(s, line(p), a) === p || this.reach.get(p).has(onLine(s, line(p), a))));
        if (carried.length >= 1) picks.push({ f, ref, lo, hi, pos: a, n: carried.length });
      }

      // 3. The range stops before this line.
      const short = picks.filter((p) => own < p.lo || own > p.hi).sort((p, q) => (q.f === x.target) - (p.f === x.target) || q.n - p.n)[0];
      const covered = picks.filter((p) => own >= p.lo && own <= p.hi);
      if (short && !covered.some((p) => p.f === x.target)) {
        return { kind: 'range', at: short.f, lo: short.lo, hi: short.hi, byRow, ref: short.ref, tries: null };
      }

      // 4. A SUMIF style formula skipped it because its label matches nothing.
      const cond = covered.find((p) => this.isConditional(p.f));
      if (cond) {
        for (const ref of this.refs.get(cond.f)) {
          if (!ref.range || ref.s !== s) continue;
          const pos = byRow ? ref.c1 : ref.r1;
          const at = onLine(s, own, pos), cell = this.cell(at);
          if (pos === cond.pos || (cell && (cell.f || typeof cell.v !== 'string'))) continue;
          const label = cell ? String(cell.v) : '';
          const good = new Map(), totalFor = new Map();
          for (const p of peers) { const pc = this.cell(onLine(s, line(p), pos)); if (pc && typeof pc.v === 'string') good.set(pc.v, (good.get(pc.v) || 0) + 1); }
          // Also learn labels from the category totals themselves, in case this category has no other items.
          for (const fk of this.formulas) {
            if (!this.isConditional(fk)) continue;
            const refs = this.refs.get(fk);
            if (!refs.some((q) => q.range && q.s === s && (byRow ? q.c1 === pos && q.c2 === pos : q.r1 === pos && q.r2 === pos))) continue;
            const words = refs.filter((q) => !q.range).map((q) => this.cell(key(q.s, q.r1, q.c1))).filter((q) => q && typeof q.v === 'string').map((q) => q.v)
              .concat((this.cell(fk).f.match(/"[^"*?<>=]+"/g) || []).map((q) => q.slice(1, -1)));
            for (const w of words) { if (!good.has(w)) good.set(w, 0); totalFor.set(w.trim().toLowerCase(), fk); }
          }
          if (!good.size) continue;
          const close = [...good.keys()].map((w) => ({ w, d: distance(label.trim().toLowerCase(), w.trim().toLowerCase()) }))
            .filter((o) => label.trim() && o.d <= Math.min(2, Math.floor(o.w.length / 3))).sort((p, q) => p.d - q.d || good.get(q.w) - good.get(p.w));
          // With no grand total to compare against, point at the category this line belongs to.
          const home = close[0] && totalFor.get(close[0].w.trim().toLowerCase());
          if (this.isConditional(x.target)) x.target = home || x.target;
          return { kind: 'category', only: !home && this.isConditional(x.target), at, label, suggestion: close[0] && close[0].w, tries: close.slice(0, 3).map((o) => [{ k: at, v: o.w }]) };
        }
      }

      // 5. A plain A1+A2+A3 total that left this one out.
      const [ts] = unkey(x.target);
      const f = this.cell(x.target).f;
      if (ts === s && !/[A-Z]\(/i.test(f) && this.refs.get(x.target).some((q) => !q.range && peers.includes(key(q.s, q.r1, q.c1)))) {
        return { kind: 'range', plain: true, at: x.target, tries: [[{ k: x.target, f: f + '+' + a1(r, c) }]] };
      }
      return { kind: 'unknown', at: null, tries: [] };
    }

    apply(changes) {
      for (const ch of changes) {
        this.set(ch.k, ch.f ? '=' + ch.f.replace(/_xlfn\.|_xlws\./g, '') : typeof ch.v === 'string' ? "'" + ch.v : ch.v);
      }
    }
    undo(changes) { for (const ch of changes) this.set(ch.k, this.toEngine(this.cell(ch.k))); }

    // A fix only counts if, after applying it, the ignored numbers really move the total.
    prove(f) {
      if (f.kind === 'range' && !f.plain) {
        const lines = f.cells.map((k) => unkey(k)[f.byRow ? 1 : 2]);
        const lo = Math.min(f.lo, ...lines), hi = Math.max(f.hi, ...lines);
        const next = rewriteRefs(this.cell(f.at).f, (ref) => {
          const same = f.byRow ? ref.r1 === f.lo && ref.r2 === f.hi : ref.c1 === f.lo && ref.c2 === f.hi;
          if (!ref.range || ref.whole || !same) return null;
          if (f.byRow) { ref.r1 = lo; ref.r2 = hi; } else { ref.c1 = lo; ref.c2 = hi; }
          return refText(ref);
        });
        f.tries = [[{ k: f.at, f: next }]];
      }
      if (f.kind === 'range' && f.plain) {
        f.tries = [[{ k: f.at, f: this.cell(f.at).f + f.cells.map((k) => '+' + a1(unkey(k)[1], unkey(k)[2])).join('') }]];
      }
      f.before = this.value(f.target);
      for (const changes of f.tries || []) {
        this.apply(changes);
        const after = this.value(f.target);
        let ok = !(after && typeof after === 'object');
        if (ok) for (const k of f.cells) {
          const input = this.byKey.get(k);
          const now = changes.find((ch) => ch.k === k);
          const base = now ? now.v : input.v;
          const put = (v) => this.set(k, input.text && !now ? "'" + v : v);
          put(base + Math.max(1, Math.abs(base)) * 1000);
          if (same(this.value(f.target), after)) ok = false;
          put(base);
          if (!now) this.set(k, this.toEngine(this.cell(k)));
          if (!ok) break;
        }
        this.undo(changes);
        if (ok) { f.fix = changes; f.after = after; break; }
      }
      delete f.tries;
    }

    // Apply every proven fix together and pick the result that matters most.
    combine() {
      const used = new Set();
      this.fixes = [];
      for (const f of this.findings) {
        if (!f.fix || f.skip) continue;
        f.clash = f.fix.some((ch) => used.has(ch.k));
        if (f.clash) continue;
        f.fix.forEach((ch) => used.add(ch.k));
        this.fixes.push(...f.fix);
      }
      const load = new Map();
      for (const i of this.inputs) for (const f of this.reach.get(i.k)) load.set(f, (load.get(f) || 0) + 1);
      const before = new Map(this.formulas.map((k) => [k, this.value(k)]));
      this.apply(this.fixes);
      this.newValues = new Map(this.formulas.concat(this.fixes.filter((x) => x.f).map((x) => x.k)).map((k) => [k, this.value(k)]));
      const pool = [...load].filter(([k]) => typeof before.get(k) === 'number' && !this.untested.has(k));
      const changed = pool.filter(([k]) => !same(before.get(k), this.newValues.get(k)));
      const ends = (list) => { const e = list.filter(([k]) => !this.downstream(k).size); return e.length ? e : list; };
      const best = ends(changed.length ? changed : pool).sort((a, b) => b[1] - a[1])[0];
      this.headline = best ? { k: best[0], before: before.get(best[0]), after: this.newValues.get(best[0]) } : null;
      this.undo(this.fixes);
    }

    /* ---- words and numbers for people ---- */

    label(k) {
      const [s, r, c] = unkey(k), row = this.model.sheets[s].grid[r] || [];
      const beside = row[c - 1], isTotal = this.refs.has(k) && this.refs.get(k).some((x) => x.range);
      if (isTotal && beside && !beside.f && typeof beside.v === 'string' && beside.v.trim()) return beside.v.trim();
      for (let i = 0; i < c; i++) { const x = row[i]; if (x && typeof x.v === 'string' && textToNumber(x.v) === null && x.v.trim()) return x.v.trim(); }
      return this.header(k);
    }
    header(k) {
      const [s, r, c] = unkey(k), grid = this.model.sheets[s].grid;
      for (let i = r - 1; i >= 0; i--) { const x = grid[i][c]; if (x && !x.f && typeof x.v === 'string' && textToNumber(x.v) === null && x.v.trim()) return x.v.trim(); }
      return '';
    }
    show(k, v) {
      if (v && typeof v === 'object') return v.value || 'error';
      if (typeof v !== 'number') return v == null ? '' : String(v);
      const cell = this.cell(k), z = cell && cell.z;
      if (z && z !== 'General') { try { return XLSX.SSF.format(z, v).trim(); } catch (e) { /* fall through */ } }
      return v.toLocaleString('en-US', { maximumFractionDigits: 2 });
    }
  }

  function same(a, b) {
    if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
    return (a && a.value ? a.value : a) === (b && b.value ? b.value : b);
  }

  function distance(a, b) {
    let prev = Array.from({ length: b.length + 1 }, (_, i) => i);
    for (let i = 1; i <= a.length; i++) {
      const row = [i];
      for (let j = 1; j <= b.length; j++) row[j] = Math.min(prev[j] + 1, row[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = row;
    }
    return prev[b.length];
  }

  /* ---------- writing the repaired copy ---------- */

  // Edits only the cells that need it inside the original file, so formatting stays as it was.
  function repair(tester, XML) {
    const Parser = (XML && XML.DOMParser) || DOMParser, Serializer = (XML && XML.XMLSerializer) || XMLSerializer;
    const files = fflate.unzipSync(tester.model.bytes);
    const open = (path) => new Parser().parseFromString(fflate.strFromU8(files[path]), 'application/xml');
    const save = (path, doc) => {
      const xml = new Serializer().serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/, '');
      files[path] = fflate.strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml);
    };
    const edits = new Map(tester.fixes.map((x) => [x.k, x]));
    tester.model.sheets.forEach((sh, s) => {
      const touched = tester.formulas.some((k) => +k.split(':')[0] === s) || tester.fixes.some((x) => unkey(x.k)[0] === s);
      if (!touched || !sh.path) return;
      const doc = open(sh.path), ns = doc.documentElement.namespaceURI;
      const el = (name, text) => { const e = doc.createElementNS(ns, doc.documentElement.prefix ? doc.documentElement.prefix + ':' + name : name); if (text !== undefined) e.appendChild(doc.createTextNode(text)); return e; };
      const child = (c, name) => { for (let n = c.firstChild; n; n = n.nextSibling) if (n.localName === name) return n; return null; };
      const cells = doc.getElementsByTagNameNS(ns, 'c');
      let done = 0;
      for (let i = 0; i < cells.length; i++) {
        const c = cells[i], ref = c.getAttribute('r');
        if (!ref) continue;
        const p = XLSX.utils.decode_cell(ref), k = key(s, p.r, p.c), model = tester.cell(k), edit = edits.get(k);
        if (edit) {
          done++;
          while (c.firstChild) c.removeChild(c.firstChild);
          c.removeAttribute('t');
          if (edit.f) c.appendChild(el('f', edit.f));
          else if (typeof edit.v === 'number') c.appendChild(el('v', String(edit.v)));
          else { c.setAttribute('t', 'inlineStr'); const is = el('is'), t = el('t', edit.v); if (edit.v !== edit.v.trim()) t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve'); is.appendChild(t); c.appendChild(is); }
        }
        const f = child(c, 'f');
        // Shared formulas depend on one master cell, so write each one out in full.
        if (f && f.getAttribute('t') === 'shared' && model) {
          for (const a of ['t', 'si', 'ref']) f.removeAttribute(a);
          f.textContent = model.raw;
        }
        if (f && tester.newValues.has(k) && !tester.untested.has(k)) {
          const v = tester.newValues.get(k);
          const old = child(c, 'v');
          if (old) c.removeChild(old);
          c.removeAttribute('t');
          if (typeof v === 'number') c.appendChild(el('v', String(v)));
          else if (typeof v === 'boolean') { c.setAttribute('t', 'b'); c.appendChild(el('v', v ? '1' : '0')); }
          else if (typeof v === 'string') { c.setAttribute('t', 'str'); c.appendChild(el('v', v)); }
          else if (v && v.value) { c.setAttribute('t', 'e'); c.appendChild(el('v', v.value)); }
        }
      }
      const wanted = tester.fixes.filter((x) => unkey(x.k)[0] === s).length;
      if (done !== wanted) throw new Error('The repaired copy could not be written for this file. Make the changes listed on the right in Excel instead.');
      save(sh.path, doc);
    });
    // Ask Excel to recalculate everything when the copy is opened.
    const wb = open('xl/workbook.xml'), wns = wb.documentElement.namespaceURI;
    let calc = wb.getElementsByTagNameNS(wns, 'calcPr')[0];
    if (calc) { calc.setAttribute('fullCalcOnLoad', '1'); save('xl/workbook.xml', wb); }
    return fflate.zipSync(files, { level: 6 });
  }

  function analyze(data, fileName) { return new Tester(readWorkbook(data, fileName)).run(); }

  return { analyze, readWorkbook, Tester, repair, readRefs, shiftFormula, textToNumber, expandTables, key, unkey, a1, colName, same, HyperFormula };
});
