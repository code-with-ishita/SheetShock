/* SheetShock page code: loads files, plays the test, shows the report. The testing itself is in engine.js. */
(function () {
  'use strict';
  const S = window.SheetShock;
  const $ = (id) => document.getElementById(id);
  const MAX_ROWS = 1000, MAX_COLS = 60;
  const calm = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  let test = null, sheetNow = 0, tds = new Map(), marks = new Map(), overlay = new Map(), picked = null, play = null, repaired = null;

  // Tiny element builder. Text is always set as text, so nothing in a file can run as code.
  function el(tag, props, ...kids) {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(props || {})) {
      if (k === 'on') for (const [ev, fn] of Object.entries(v)) e.addEventListener(ev, fn);
      else if (k in e && k !== 'list') e[k] = v; else e.setAttribute(k, v);
    }
    e.append(...kids.flat().filter((x) => x != null && x !== false));
    return e;
  }
  const count = (n, one, many) => n.toLocaleString() + ' ' + (n === 1 ? one : many || one + 's');

  /* ---------- opening files ---------- */

  function fail(message) { const e = $('error'); e.textContent = message; e.hidden = !message; }

  function goHome() {
    stopPlay(); test = null; repaired = null;
    document.body.className = 'is-home';
    $('landing').hidden = false; $('lab').hidden = true; $('file').value = ''; fail('');
    window.scrollTo(0, 0);
  }

  function open(bytes, name, options) {
    fail('');
    document.body.style.cursor = 'progress';
    // Let the browser paint before a big file keeps it busy.
    setTimeout(() => {
      let next;
      try { next = S.analyze(bytes, name); }
      catch (e) {
        document.body.style.cursor = '';
        const known = /\.$/.test(e.message);
        if (!known) console.error(e);
        goHome();
        fail(known ? e.message : 'SheetShock could not test this workbook. Something in it is not supported yet.');
        return;
      }
      document.body.style.cursor = '';
      stopPlay();
      test = next; repaired = (options && options.repaired) || null;
      marks = new Map(); overlay = new Map(); picked = null;
      document.body.className = '';
      $('landing').hidden = true; $('lab').hidden = false;
      window.scrollTo(0, 0);
      const first = test.inputs.length ? S.unkey(test.inputs[0].k)[0] : 0;
      drawSheet(first); drawDock();
      runShow();
    }, 30);
  }

  async function take(file) {
    if (!file) return;
    if (file.size > 25 * 1024 * 1024) return fail('This file is over 25 MB, which is too big to test in a browser.');
    try { open(new Uint8Array(await file.arrayBuffer()), file.name); }
    catch (e) { fail('This file could not be opened. If it is open in Excel, close it there and try again.'); }
  }

  $('file').addEventListener('change', (e) => { take(e.target.files[0]); e.target.value = ''; });
  $('home').addEventListener('click', goHome);
  document.addEventListener('dragover', (e) => { e.preventDefault(); $('drop').classList.add('over'); });
  document.addEventListener('dragleave', (e) => { if (!e.relatedTarget) $('drop').classList.remove('over'); });
  document.addEventListener('drop', (e) => { e.preventDefault(); $('drop').classList.remove('over'); take(e.dataTransfer.files[0]); });
  document.querySelectorAll('[data-sample]').forEach((b) => b.addEventListener('click', () => {
    const raw = atob(window.SHEETSHOCK_SAMPLES[b.dataset.sample]);
    open(Uint8Array.from(raw, (ch) => ch.charCodeAt(0)), b.dataset.sample);
  }));

  /* ---------- drawing the sheet ---------- */

  function shown(k) {
    const cell = test.cell(k);
    if (overlay.has(k)) return test.show(k, overlay.get(k));
    if (cell.f && cell.v === undefined) return test.show(k, test.value(k));
    return cell.w !== undefined ? String(cell.w).trim() : test.show(k, cell.v);
  }

  function drawTabs() {
    const bad = test.model.sheets.map(() => 0);
    for (const [k, m] of marks) if (m === 'dead') bad[S.unkey(k)[0]]++;
    $('tabs').replaceChildren(...test.model.sheets.map((sh, i) => el('button', {
      type: 'button', role: 'tab', ariaSelected: String(i === sheetNow), on: { click: () => { stopPlay(true); drawSheet(i); } },
    }, sh.name, bad[i] ? el('i', { title: 'Ignored numbers' }, String(bad[i])) : null)));
  }

  function drawSheet(s) {
    sheetNow = s; tds = new Map();
    const sh = test.model.sheets[s], rows = Math.min(sh.rows, MAX_ROWS), cols = Math.max(Math.min(sh.cols, MAX_COLS), 1);
    const head = el('tr', {}, el('th', {}));
    for (let c = 0; c < cols; c++) head.append(el('th', {}, S.colName(c)));
    const body = el('tbody');
    for (let r = 0; r < rows; r++) {
      const tr = el('tr', {}, el('th', {}, String(r + 1)));
      for (let c = 0; c < cols; c++) {
        const td = el('td'), cell = sh.grid[r][c];
        if (cell) {
          const k = S.key(s, r, c), input = test.byKey.get(k);
          td.textContent = shown(k);
          const next = sh.grid[r][c + 1];
          if (typeof cell.v === 'number' || input) td.classList.add('num');
          else if (!next && td.textContent.length > 12) td.classList.add('spill');
          if (cell.f) { td.classList.add('calc', 'tap'); td.title = '=' + cell.f; }
          if (input) td.classList.add('tap');
          if (cell.f || input) td.addEventListener('click', () => { stopPlay(true); pick(k); });
          tds.set(k, td);
          paint(k);
        }
        tr.append(td);
      }
      body.append(tr);
    }
    const parts = [el('table', {}, el('thead', {}, head), body)];
    if (sh.rows > rows || sh.cols > cols) parts.push(el('p', { className: 'more' }, 'Showing the first ' + rows + ' rows and ' + cols + ' columns. The whole sheet was tested.'));
    $('grid').replaceChildren(...parts);
    drawTabs();
  }

  function paint(k) {
    const td = tds.get(k);
    if (!td) return;
    td.classList.remove('ok', 'dead', 'cause', 'moved');
    if (marks.get(k)) td.classList.add(marks.get(k));
    if (overlay.has(k)) td.classList.add('moved');
    td.classList.toggle('pick', k === picked);
    td.textContent = shown(k);
  }

  function showCell(k) {
    const s = S.unkey(k)[0];
    if (s !== sheetNow) drawSheet(s);
    const td = tds.get(k);
    if (td) td.scrollIntoView({ block: 'center', inline: 'nearest', behavior: calm ? 'auto' : 'smooth' });
    return td;
  }

  function jolt(td, name) { if (!td) return; td.classList.remove(name); void td.offsetWidth; td.classList.add(name); }

  /* ---------- playing the test ---------- */

  function missed(k) { const f = test.findings.find((x) => x.cells.includes(k)); return f && f.target; }
  function deadSet() { return new Set(test.findings.flatMap((f) => f.cells)); }

  function finalMarks() {
    marks = new Map();
    const dead = deadSet();
    for (const i of test.inputs) if (dead.has(i.k)) marks.set(i.k, 'dead'); else if (test.reach.get(i.k).size) marks.set(i.k, 'ok');
    for (const f of test.findings) if (f.at && marks.get(f.at) !== 'dead') marks.set(f.at, 'cause');
  }

  function runShow() {
    if (calm || !test.inputs.length) return finish();
    const order = test.inputs, dead = deadSet(), started = performance.now();
    const length = repaired ? 2200 : Math.min(7000, Math.max(2500, order.length * 150));
    const bar = el('progress', { max: order.length, value: 0 });
    $('verdict').className = 'verdict';
    $('verdict').replaceChildren(
      el('div', {}, el('h2', {}, repaired ? 'Re-testing the repaired copy' : 'Shocking every number'), bar),
      el('div', { className: 'acts' }, el('button', { type: 'button', className: 'btn plain', on: { click: () => stopPlay(true) } }, 'Skip to results')));
    const now = el('b'), change = el('p'), moved = el('p'), list = el('ul');
    $('report').replaceChildren(el('div', { className: 'live' }, el('h2', {}, 'Live test'), now, change, moved, list));
    let i = 0, last = null;
    play = { frame: 0 };
    const step = (t) => {
      const upto = Math.min(order.length, Math.ceil(((t - started) / length) * order.length));
      for (; i < upto; i++) {
        const x = order[i], isDead = dead.has(x.k), reach = test.reach.get(x.k);
        marks.set(x.k, isDead ? 'dead' : reach.size ? 'ok' : '');
        if (last) { const old = tds.get(last); if (old) old.classList.remove('hit'); paint(last); }
        last = x.k;
        if (isDead) list.append(el('li', {}, test.label(x.k) + ' (' + test.ref(x.k) + ') never reached ' + (test.label(missed(x.k)) || test.ref(missed(x.k)))));
        if (i === upto - 1) {
          const s = S.unkey(x.k)[0];
          if (s !== sheetNow) drawSheet(s);
          const td = tds.get(x.k);
          paint(x.k);
          if (td) { td.classList.add('hit'); const g = $('grid'), y = td.offsetTop; if (y > g.scrollTop + g.clientHeight - 90 || y < g.scrollTop + 40) g.scrollTop = y - g.clientHeight / 2; }
          for (const f of reach) jolt(tds.get(f), 'jolt');
          now.textContent = test.label(x.k) || test.ref(x.k);
          change.textContent = test.ref(x.k) + ': ' + test.show(x.k, x.v) + ' becomes ' + test.show(x.k, Math.round(x.v * 1.1 + 1));
          moved.textContent = reach.size ? count(reach.size, 'formula') + ' moved' : 'Nothing moved';
          bar.value = i + 1;
        }
      }
      if (i < order.length) play.frame = requestAnimationFrame(step); else { const p = play; play.timer = setTimeout(() => { if (play === p) { play = null; finish(); } }, 500); }
    };
    play.frame = requestAnimationFrame(step);
  }

  function stopPlay(andFinish) {
    if (!play) return;
    cancelAnimationFrame(play.frame); clearTimeout(play.timer); play = null;
    if (andFinish && test) finish();
  }

  function finish() {
    finalMarks();
    drawSheet(sheetNow);
    drawVerdict(); drawReport();
    if (test.findings.length) { const k = test.findings[0].cells[0]; showCell(k); }
  }

  /* ---------- the result ---------- */

  function drawVerdict() {
    const v = $('verdict'), h = test.headline, n = deadSet().size;
    const again = el('button', { type: 'button', className: 'btn plain', on: { click: goHome } }, 'Test another file');
    if (repaired) {
      v.className = 'verdict' + (n ? '' : ' good');
      v.replaceChildren(
        el('div', {}, el('h2', {}, repaired.k ? test.label(repaired.k) + ': ' + test.show(repaired.k, test.value(repaired.k)) : 'Repaired copy'),
          el('p', {}, n ? count(n, 'number is', 'numbers are') + ' still ignored. Check the list.' : 'Re-tested the repaired copy. No ignored numbers found.')),
        el('div', { className: 'acts' }, el('button', { type: 'button', className: 'btn', on: { click: () => save(repaired.bytes, test.model.fileName) } }, 'Download repaired copy'), again));
      return;
    }
    if (!test.findings.length) {
      v.className = 'verdict good';
      v.replaceChildren(el('div', {}, el('h2', {}, 'No ignored numbers found'),
        el('p', {}, count(test.inputs.length, 'number') + ' shocked across ' + count(test.formulas.length, 'formula') + '. This checks for ignored numbers, not every kind of mistake.')), el('div', { className: 'acts' }, again));
      return;
    }
    v.className = 'verdict';
    const changed = h && test.fixes.length && !S.same(h.before, h.after);
    const title = changed
      ? el('h2', {}, test.label(h.k) + ': ', el('del', {}, test.show(h.k, h.before)), ' ' + test.show(h.k, h.after) + ' after fixes')
      : el('h2', {}, count(n, 'number is', 'numbers are') + ' being ignored');
    v.replaceChildren(
      el('div', {}, title, el('p', {}, count(test.inputs.length, 'number') + ' shocked, ' + n + ' ignored, ' + count(test.findings.length, 'cause') + ' found.')),
      el('div', { className: 'acts' },
        test.findings.some((f) => f.fix) ? el('button', { type: 'button', className: 'btn', disabled: !test.fixes.length, on: { click: fixAndRetest } }, 'Fix and re-test') : null, again));
  }

  function names(f) {
    const all = [...new Set(f.cells.map((k) => test.label(k) || test.ref(k)))];
    return all.length > 4 ? all.slice(0, 3).join(', ') + ' and ' + (all.length - 3) + ' more' : all.length > 1 ? all.slice(0, -1).join(', ') + ' and ' + all[all.length - 1] : all[0];
  }

  function words(f) {
    const home = S.unkey(f.cells[0])[0], total = test.label(f.target) || test.ref(f.target, home), who = names(f);
    const lines = new Set(f.cells.map((k) => S.unkey(k)[f.group.line === 'row' ? 1 : 2])).size;
    const at = f.at && test.ref(f.at, home);
    if (f.kind === 'range') {
      const unit = f.group.line === 'row' ? 'row' : 'column';
      return [count(lines, unit + ' is', unit + 's are') + ' missing from ' + total,
        f.plain ? who + (lines === 1 ? ' is' : ' are') + ' not in the formula in ' + at + '.'
          : who + '. The formula in ' + at + ' covers ' + (f.byRow ? 'rows ' + (f.lo + 1) + ' to ' + (f.hi + 1) : 'columns ' + S.colName(f.lo) + ' to ' + S.colName(f.hi)) + ' only.'];
    }
    if (f.kind === 'typed') return [who + ' has a typed number where a formula belongs',
      at + ' is fixed at ' + shown(f.at) + ', so changing ' + f.cells.map((k) => test.ref(k)).join(' or ') + ' does nothing. The cells around it use a formula.'];
    if (f.kind === 'text') return [who + ' is stored as text', at + ' looks like a number, but Excel treats it as a word, so ' + total + ' skips it.'];
    if (f.kind === 'category') return [f.label.trim() ? '“' + f.label + '” matches no category' : who + ' has no category',
      who + ' is left out of ' + (f.only ? 'every category total' : total) + ' because of the label in ' + at + '.'];
    return [who + ' never reaches ' + total, 'Its neighbours move ' + test.ref(f.target, home) + ' and this one does not. That can be on purpose, so check it.'];
  }

  function drawReport() {
    const box = [];
    if (test.findings.length) box.push(el('h2', {}, 'What went wrong'));
    for (const f of test.findings) {
      const [title, why] = words(f), item = el('article', { className: 'find' });
      item.append(el('h3', {}, el('button', { type: 'button', on: { click: () => { for (const k of f.cells.concat(f.at || [])) { const td = k === f.cells[0] ? showCell(k) : tds.get(k); jolt(td, 'focus'); } } } }, title)), el('p', {}, why));
      if (f.fix) {
        const ch = f.fix[0], cell = test.cell(ch.k), home = S.unkey(f.cells[0])[0];
        const old = cell.f ? '=' + cell.f : f.kind === 'text' ? '"' + cell.v + '"' : String(cell.v);
        item.append(el('div', { className: 'swap' },
          el('span', {}, 'Change ' + test.ref(ch.k, home)),
          el('del', {}, el('code', {}, old)), el('ins', {}, el('code', {}, ch.f ? '=' + ch.f : String(ch.v)))));
        const total = test.label(f.target) || test.ref(f.target, home);
        item.append(el('p', {}, S.same(f.before, f.after) ? total + ' stays at ' + test.show(f.target, f.before) + ' for now, but it will react to changes.'
          : total + ' goes from ' + test.show(f.target, f.before) + ' to ' + test.show(f.target, f.after) + '.'));
        if (f.clash) item.append(el('p', {}, 'Another fix changes the same cell, so do this one after re-testing.'));
        else item.append(el('label', { className: 'keep' }, el('input', { type: 'checkbox', checked: !f.skip, on: { change: (e) => { f.skip = !e.target.checked; test.combine(); drawVerdict(); } } }), 'Include this fix'));
      } else item.append(el('p', {}, el('b', {}, 'No automatic fix. '), 'Open the file and check this by hand.'));
      box.push(item);
    }
    if (!test.findings.length) box.push(el('h2', {}, 'All clear'), el('p', { style: 'margin-top:8px' }, 'Every number that sits with counted numbers is counted too. Click any number in the sheet to test it yourself.'));

    const notes = el('div', { className: 'notes' });
    const checked = test.formulas.length - test.unsure.length;
    notes.append(el('p', {}, 'Recalculated ' + checked + ' of ' + count(test.formulas.length, 'formula') + (test.matched === test.formulas.length ? ', and every result matches the file.' : '.')));
    const group = (title, items) => notes.append(el('details', {}, el('summary', {}, title), el('ul', {}, items.slice(0, 30).map((x) => el('li', {}, x)), items.length > 30 ? el('li', {}, 'and ' + (items.length - 30) + ' more') : null)));
    if (test.unsure.length) group(count(test.unsure.length, 'formula') + ' could not be tested', test.unsure.map((u) => test.ref(u.k, -1) + ' ' + u.why));
    if (test.quiet.length) group(count(test.quiet.length, 'other number affects', 'other numbers affect') + ' no formula', ['Usually IDs, years or notes.'].concat(test.quiet.map((k) => test.ref(k, -1) + (test.header(k) ? ' (' + test.header(k) + ')' : ''))));
    box.push(notes);
    $('report').replaceChildren(...box);
    $('report').scrollTop = 0;
  }

  function fixAndRetest() {
    let bytes;
    try { bytes = S.repair(test); }
    catch (e) {
      console.error(e);
      $('report').prepend(el('p', { className: 'error', role: 'alert' }, 'The repaired copy could not be written for this file. Make the changes listed below in Excel instead.'));
      return;
    }
    const h = test.headline;
    open(bytes, test.model.fileName.replace(/(\.xls[xm])?$/i, '-repaired$1'), { repaired: { bytes, k: h && h.k } });
  }

  function save(bytes, name) {
    const url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = el('a', { href: url, download: name });
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  /* ---------- shocking one cell by hand ---------- */

  function clearOverlay() { const old = [...overlay.keys()]; overlay = new Map(); old.forEach(paint); }

  function pick(k) {
    const old = picked; picked = k; clearOverlay();
    if (old) paint(old);
    paint(k); drawDock();
  }

  function drawDock() {
    const dock = $('dock');
    dock.onsubmit = (e) => e.preventDefault();
    if (!picked) return dock.replaceChildren(el('p', {}, 'Click any number in the sheet to shock it yourself.'));
    const cell = test.cell(picked), input = test.byKey.get(picked), name = test.label(picked);
    if (!input) return dock.replaceChildren(el('p', {}, el('b', {}, test.ref(picked) + (name ? ', ' + name : '')), ' calculates ', el('code', {}, '=' + cell.f)));
    const box = el('input', { type: 'text', inputMode: 'decimal', value: String(input.v), ariaLabel: 'New value' });
    const out = el('p', { className: 'out', role: 'status' }, 'Type a new value and see what notices.');
    const reset = el('button', { type: 'button', className: 'btn plain', hidden: true, on: { click: () => { clearOverlay(); drawDock(); } } }, 'Put it back');
    dock.onsubmit = (e) => {
      e.preventDefault();
      const v = S.textToNumber(box.value);
      out.className = 'out';
      if (v === null) { out.textContent = 'Type a number, for example 50000.'; return; }
      if (v === input.v) { out.textContent = 'That is the value it already has. Try a different one.'; return; }
      clearOverlay();
      const before = new Map(test.formulas.map((f) => [f, test.value(f)]));
      test.set(picked, input.text ? "'" + v : v);
      const moved = test.formulas.filter((f) => !test.untested.has(f) && !S.same(before.get(f), test.value(f)));
      overlay.set(picked, v);
      moved.forEach((f) => overlay.set(f, test.value(f)));
      test.set(picked, test.toEngine(cell));
      for (const f of overlay.keys()) { paint(f); jolt(tds.get(f), 'jolt'); }
      reset.hidden = false;
      const home = S.unkey(picked)[0], unsure = [...test.downstream(picked)].some((d) => test.untested.has(d));
      const target = missed(picked), skipped = target && !moved.includes(target);
      if (skipped) { out.className = 'out none'; out.textContent = (test.label(target) || 'The total') + ' (' + test.ref(target, home) + ') did not move. It is still ' + test.show(target, before.get(target)) + '.' + (moved.length ? ' Only ' + count(moved.length, 'other formula') + ' noticed.' : ''); return; }
      if (!moved.length) { out.className = 'out none'; out.textContent = unsure ? 'This number feeds a formula SheetShock could not test.' : 'Nothing moved. None of the ' + count(test.formulas.length, 'formula') + ' noticed.'; return; }
      const last = moved.slice().sort((a, b) => test.downstream(a).size - test.downstream(b).size).slice(0, 2);
      out.textContent = count(moved.length, 'formula') + ' moved. ' + last.map((f) => (test.label(f) || test.ref(f, home)) + ': ' + test.show(f, before.get(f)) + ' to ' + test.show(f, overlay.get(f))).join('; ') + '.';
    };
    dock.replaceChildren(el('div', { className: 'line' }, el('b', {}, test.ref(picked) + (name ? ', ' + name : '')), box, el('button', { type: 'submit', className: 'btn' }, 'Shock it'), reset), out);
    box.focus({ preventScroll: true }); box.select();
  }

  /* ---------- the small budget on the start page ---------- */

  (function mini() {
    const items = [['Venue', 40000], ['Food', 18000], ['Travel', 12000], ['Security', 25000]];
    const hf = S.HyperFormula.buildFromArray(items.map((x) => x.slice()).concat([['Total', '=SUM(B1:B3)']]), { licenseKey: 'gpl-v3' });
    const money = (n) => '₹' + Math.round(n).toLocaleString('en-US');
    const total = el('td', {}, money(hf.getCellValue({ sheet: 0, row: 4, col: 1 })));
    const totalRow = el('tr', {}, el('td', {}, 'Total'), total);
    const rows = items.map(([name, v], r) => {
      const tr = el('tr');
      const box = el('input', { type: 'text', inputMode: 'numeric', value: v.toLocaleString('en-US'), ariaLabel: name + ' cost', on: {
        input: () => {
          const n = S.textToNumber(box.value || '0');
          if (n === null) return;
          const before = hf.getCellValue({ sheet: 0, row: 4, col: 1 });
          hf.setCellContents({ sheet: 0, row: r, col: 1 }, [[n]]);
          const after = hf.getCellValue({ sheet: 0, row: 4, col: 1 });
          rows.forEach((x) => x.classList.remove('dead'));
          if (after !== before) { total.textContent = money(after); jolt(totalRow, 'moved'); $('miniSay').textContent = 'The total moved, so ' + name + ' is counted.'; }
          else if (r === 3) { tr.classList.add('dead'); $('miniSay').textContent = 'The total did not move. Security is not counted, and nothing on the sheet warned you.'; }
        } } });
      tr.append(el('td', {}, name), el('td', {}, box));
      return tr;
    });
    $('mini').append(el('tbody', {}, rows, totalRow));
  })();
})();
