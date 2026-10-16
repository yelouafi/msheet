/* Scenes 6-11: normal vs packed, keys, storage, expansion, read index, code map. */
(function (g) {
  'use strict';
  const S = g.Sim, OB = g.OB, h = OB.h, s = OB.s;
  const copy = (o) => Object.assign({}, o);
  const btn = (parent, text, cls) => h('button', { type: 'button', class: cls || '' }, parent, text);
  const controls = (parent) => h('div', { class: 'controls' }, parent);
  const popcount = (m) => { m >>>= 0; let c = 0; while (m) { c += m & 1; m >>>= 1; } return c; };

  /* 6. the race */
  OB.scenes.s6 = function (root) {
    const bar = controls(root);
    const ls = h('label', {}, bar, 'Command '); const sel = h('select', {}, ls);
    [['edit', 'Edit one cell'], ['open', 'Open a document'], ['full', 'Recalculate all']].forEach(([v, t]) => h('option', { value: v }, sel, t));
    const go = btn(bar, 'Run both lanes', 'go');
    const lanes = h('div', { class: 'lanes' }, root);
    const STAGES = [['compile', 'Compile'], ['select', 'Select dirty'], ['order', 'Order'], ['evaluate', 'Evaluate'], ['reconcile', 'Reconcile']];
    const REASON = { select: 'bulk selection only for recalculate-all', order: 'reference cursor not used for incremental edits' };
    function lane(title, packed) {
      const el = h('div', { class: 'lane' }, lanes); h('h3', {}, el, title);
      const rows = {};
      STAGES.forEach(([k, n]) => { const r = h('div', { class: 'row-stage' }, el); h('div', { class: 'nm' }, r, n); rows[k] = { r, boxes: h('div', { class: 'boxes' }, r), tape: packed ? h('div', { class: 'tape2' }, r) : null }; });
      const heap = h('div', { class: 'heap' }, el, '0'); h('div', { class: 'hint' }, el, packed ? 'objects allocated (illustrative); the tape never piles up' : 'objects allocated (illustrative)');
      return { el, rows, heap, n: 0 };
    }
    const L = lane('Generic: objects pile up', false), R = lane('Packed: one cursor, one tape', true);
    let token = 0;
    function reset() { [L, R].forEach((x) => { STAGES.forEach(([k]) => { x.rows[k].boxes.textContent = ''; if (x.rows[k].tape) { x.rows[k].tape.textContent = ''; x.rows[k].tape.style.display = 'none'; } x.rows[k].r.classList.remove('grey'); }); x.n = 0; x.heap.textContent = '0'; }); }
    reset();
    function spec(c, k) {
      return { compile: { box: c.parses, tape: 0, label: 'AST' }, select: { box: c.selReads + c.selQueries, tape: 0, label: 'read' },
        order: { box: c.orderArrays + c.orderObjects, tape: c.orderViews, label: 'ref' }, evaluate: { box: c.astMaterialized + c.recordExpansions, tape: c.scalarEvals, label: 'AST' },
        reconcile: { box: c.depRangeObjects, tape: c.depChannelSlots, label: 'range' } }[k];
    }
    async function readTape(tp, n, my) {
      tp.style.display = 'block'; tp.textContent = '';
      const T = 24, ticks = []; for (let i = 0; i < T; i++) { const t = h('span', {}, tp); t.style.left = 'calc(' + (i / T * 100) + '% + 6px)'; ticks.push(t); }
      const cur = h('b', { class: 'cur' }, tp), lab = h('em', {}, tp, 'read 0 values');
      for (let i = 0; i < n; i++) {
        if (token !== my) return;
        const idx = (i * 5) % T; cur.style.left = 'calc(' + (idx / T * 100) + '% + 9px)'; ticks[idx].classList.add('lit'); lab.textContent = 'read ' + (i + 1) + (i ? ' values' : ' value');
        setTimeout(() => ticks[idx].classList.remove('lit'), 450 / OB.speed);
        await OB.sleep(170);
      }
    }
    async function run() {
      const my = ++token; reset();
      const scn = sel.value, inputs = copy(OB.EX), base = scn === 'open' ? null : S.openBaseline(inputs);
      const run1 = (mode) => S.simulate({ scenario: scn, mode, inputs, baseline: base, edit: { cell: 'A1', text: '5' }, silent: true }).counters;
      const cn = run1('normal'), co = run1('optimized');
      const avail = { select: scn === 'full', order: scn !== 'edit' };
      for (const [k] of STAGES) {
        if (token !== my) return;
        const a = spec(cn, k), b = spec(co, k);
        if (avail[k] === false) { R.rows[k].r.classList.add('grey'); R.rows[k].r.dataset.note = 'generic here: ' + REASON[k]; }
        const spawn = (lane, label, i, parent) => { if (i < 9) h('span', { class: 'puff' }, parent, label); else { let o = parent.querySelector('.more'); if (!o) o = h('span', { class: 'puff more' }, parent); o.textContent = '+' + (i - 8); } lane.heap.textContent = ++lane.n; };
        const tapeJob = b.tape ? readTape(R.rows[k].tape, b.tape, my) : Promise.resolve();
        const jobs = [];
        for (let i = 0; i < a.box; i++) jobs.push(() => spawn(L, a.label, i, L.rows[k].boxes));
        for (let i = 0; i < b.box; i++) jobs.push(() => spawn(R, b.label, i, R.rows[k].boxes));
        for (const j of jobs) { j(); if (!OB.reduced) await OB.sleep(Math.max(60, 600 / (jobs.length || 1))); }
        await tapeJob; await OB.sleep(250);
      }
    }
    go.addEventListener('click', run);
    sel.addEventListener('change', () => { token++; reset(); });
  };

  /* 7. packed keys */
  OB.scenes.s7 = function (root) {
    const st = { ordinal: 0, row: 1, col: 2 };
    const big = h('div', { class: 'bignum', 'aria-live': 'polite' }, root, '0');
    const W = 53 * 17 + 4;
    const svg = s('svg', { viewBox: '0 0 ' + W + ' 80', role: 'img', 'aria-label': '53 bits of the workbook key', class: 'bits' }, root);
    const bitEls = [];
    const segs = [[52, 34, 'sheet ordinal', 19], [33, 14, 'row', 20], [13, 0, 'col', 14]];
    let x = 2;
    segs.forEach(([hi, lo, name, n], si) => {
      s('rect', { x: x - 1, y: 0, width: n * 17 + 2, height: 56, rx: 6, fill: si === 1 ? 'rgba(127,127,127,.18)' : 'rgba(127,127,127,.08)', stroke: 'none', style: 'fill:' + (si === 1 ? 'rgba(127,127,127,.2)' : 'rgba(127,127,127,.08)') }, svg);
      for (let b = hi; b >= lo; b--) { const r = s('rect', { x, y: 6, width: 15, height: 30, rx: 3 }, svg); bitEls[b] = r; const t = s('text', { x: x + 7.5, y: 49, 'text-anchor': 'middle' }, svg); t.textContent = b; x += 17; }
      const lab = s('text', { x: x - n * 17 / 2, y: 74, 'text-anchor': 'middle', style: 'font-size:15px;font-weight:800;fill:var(--ink);font-family:var(--head)' }, svg); lab.textContent = name + ' (' + n + ' bits)';
    });
    const math = h('div', { class: 'mono', style: 'font-size:14px;line-height:1.7' }, root);
    const bar = controls(root);
    const mk = (name, max, key) => { const l = h('label', {}, bar, name + ' '); const i = h('input', { type: 'range', min: 0, max, value: st[key], 'aria-label': name }, l); const v = h('span', { class: 'mono' }, l, ''); i.addEventListener('input', () => { st[key] = Number(i.value); draw(); }); return { i, v }; };
    const sO = mk('sheet', 524287, 'ordinal'), sR = mk('row', 1048575, 'row'), sC = mk('col', 16383, 'col');
    const bar2 = controls(root); const pick = h('div', { style: 'display:grid;grid-template-columns:repeat(4,42px);gap:3px' }, bar2);
    for (let r = 0; r < 4; r++) for (let c = 0; c < 4; c++) { const b = btn(pick, S.label(r, c)); b.style.padding = '2px'; b.addEventListener('click', () => { st.row = r; st.col = c; draw(); }); }
    const mx = btn(bar2, 'Last cell of the last sheet'); mx.addEventListener('click', () => { st.ordinal = 524287; st.row = 1048575; st.col = 16383; draw(); });
    h('div', { class: 'hint' }, root, 'Limits: 1,048,576 rows (2^20), 16,384 columns (2^14), 524,288 sheets (2^19).');
    let shown = 0;
    function draw() {
      const ck = st.row * 16384 + st.col, wk = st.ordinal * 2 ** 34 + ck, B = BigInt(wk);
      for (let b = 0; b < 53; b++) bitEls[b].setAttribute('class', ((B >> BigInt(b)) & 1n) ? 'on' : '');
      sO.i.value = st.ordinal; sR.i.value = st.row; sC.i.value = st.col; sO.v.textContent = st.ordinal; sR.v.textContent = st.row; sC.v.textContent = st.col;
      math.innerHTML = 'cellKey = row &times; 16384 + col = ' + st.row + ' &times; 16384 + ' + st.col + ' = <b>' + ck.toLocaleString('en-US') + '</b><br>workbookKey = ordinal &times; 2<sup>34</sup> + cellKey = ' + st.ordinal + ' &times; 17,179,869,184 + ' + ck.toLocaleString('en-US') + '<br><span class="hint">Multiplication and addition, not shifts: the value is past what 32-bit bit operators can hold.' + (wk === Number.MAX_SAFE_INTEGER ? ' This one is Number.MAX_SAFE_INTEGER.' : '') + '</span>';
      const from = shown; shown = wk;
      if (OB.reduced) big.textContent = wk.toLocaleString('en-US');
      else { const t0 = performance.now(); const step = (t) => { const k = Math.min(1, (t - t0) / 450); big.textContent = Math.round(from + (wk - from) * k).toLocaleString('en-US'); if (k < 1) requestAnimationFrame(step); else big.textContent = wk.toLocaleString('en-US'); }; requestAnimationFrame(step); }
    }
    draw();
  };

  /* 8. compact storage: one stage, real zoom */
  OB.scenes.s8 = function (root) {
    const LEVELS = ['sheet', 'block', 'masks', 'tapes'];
    const st = { level: 0, reached: 0, col: 1, band: 0, sel: 5, kind: 'numbers', occ: {}, origin: '50% 50%', dir: 'zin' };
    const key = (c, b) => c + ',' + b;
    const dens = (c, b) => (c === 1 && b === 0) ? 14 : [0, 3, 9, 20, 40, 64][(c * 3 + b * 5 + 1) % 6];
    const occOf = (c, b) => { const k = key(c, b); if (!st.occ[k]) { const n = dens(c, b), set = new Set(); for (let i = 0; i < n; i++) set.add(n === 14 ? ([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 33, 40][i]) : Math.floor(i * 64 / n)); st.occ[k] = set; } return st.occ[k]; };
    const bar = controls(root);
    const crumbs = h('div', { class: 'crumbs', role: 'navigation', 'aria-label': 'zoom level' }, bar);
    const few = btn(bar, 'Fewer than 8 cells', 'tog'); few.setAttribute('aria-pressed', 'false');
    const ls = h('label', {}, bar, 'Values '); const kind = h('select', {}, ls);
    [['numbers', 'numbers'], ['mixed', 'numbers, text, blanks'], ['errors', 'numbers and errors']].forEach(([v, t]) => h('option', { value: v }, kind, t));
    const stage = h('div', { class: 'zstage' }, root);
    const hint = h('div', { class: 'hint' }, root, '');
    const TPL = { number: { name: 'num', nodes: 2, numbers: 1, texts: 0, text: '{value:{kind:"number", value:n0}}' }, text: { name: 'text', nodes: 1, numbers: 0, texts: 1, text: '{value:t0}' }, blank: { name: 'blank', nodes: 1, numbers: 0, texts: 0, text: '{value:null}' } };
    const sample = (o) => { if (st.kind === 'mixed') { if (o % 3 === 0) return { t: 'text', v: 'r' + o }; if (o % 5 === 0) return { t: 'blank' }; } if (st.kind === 'errors') { if (o % 4 === 0) return { t: 'err', ty: '#DIV/0!' }; if (o % 7 === 0) return { t: 'err', ty: '#N/A' }; } return { t: 'number', v: (o + 1) * 10 }; };
    function go(level, origin) { st.dir = level >= st.level ? 'zin' : 'zout'; if (origin) st.origin = origin; st.level = level; st.reached = Math.max(st.reached, level); draw(); }
    const pct = (el) => { const r = el.getBoundingClientRect(), p = stage.getBoundingClientRect(); return ((r.left + r.width / 2 - p.left) / p.width * 100) + '% ' + ((r.top + r.height / 2 - p.top) / p.height * 100) + '%'; };
    function draw() {
      const occ = occOf(st.col, st.band), offs = [...occ].sort((a, b) => a - b), o = st.sel;
      const low = offs.filter((x) => x < 32).reduce((m, x) => (m | (1 << x)) >>> 0, 0), high = offs.filter((x) => x >= 32).reduce((m, x) => (m | (1 << (x - 32))) >>> 0, 0);
      const bit = o % 32, below = bit === 0 ? 0 : 0xffffffff >>> (32 - bit), word = o < 32 ? low : high, occupied = occ.has(o);
      const slot = (o < 32 ? 0 : popcount(low)) + popcount(word & below);
      crumbs.textContent = '';
      ['sheet', 'block ' + 'ABCDEF'[st.col] + (st.band + 1), 'masks', 'tapes'].forEach((t, i) => {
        if (i) h('span', { 'aria-hidden': 'true', class: 'sep' }, crumbs, '\u203a');
        const b = h('button', { type: 'button', class: 'crumb' + (i === st.level ? ' here' : '') }, crumbs, t); b.disabled = i > st.reached; b.addEventListener('click', () => go(i));
      });
      stage.textContent = ''; stage.style.setProperty('--zo', st.origin);
      const view = h('div', { class: 'zview ' + st.dir }, stage);
      if (st.level === 0) {
        h('div', { class: 'hint' }, view, 'The sheet is a tree of 64-row blocks. Click a block to zoom in. Fill shows how many cells it holds; dashed means nothing stored.');
        const g = h('div', { class: 'blocks' }, view);
        for (let b = 0; b < 4; b++) for (let c = 0; c < 6; c++) {
          const n = dens(c, b), me = c === st.col && b === st.band;
          const bt = h('button', { type: 'button', class: 'blk' + (n ? '' : ' empty') + (me ? ' me' : ''), 'aria-label': 'block ' + 'ABCDEF'[c] + (b + 1) + ', ' + n + ' cells' }, g, n ? String(n) : '');
          if (n) bt.style.background = 'color-mix(in srgb, var(--ink) ' + Math.round(6 + n * 0.45) + '%, transparent)';
          bt.addEventListener('click', () => { st.col = c; st.band = b; st.sel = Math.min(63, (occOf(c, b).values().next().value ?? 0)); go(1, pct(bt)); });
        }
      } else if (st.level === 1) {
        h('div', { class: 'hint' }, view, 'Column ' + 'ABCDEF'[st.col] + ', rows ' + (st.band * 64 + 1) + ' to ' + (st.band * 64 + 64) + '. Click a cell to follow it; click it again (or shift-click any cell to flip it).');
        const gr = h('div', { class: 'lights' }, view);
        for (let i = 0; i < 64; i++) { const b = h('button', { type: 'button', 'aria-label': 'offset ' + i + (occ.has(i) ? ' occupied' : ' empty'), class: (occ.has(i) ? 'on ' : '') + (i === o ? 'sel' : '') }, gr, String(st.band * 64 + i + 1)); b.addEventListener('click', (e) => { if (e.shiftKey) { if (occ.has(i)) occ.delete(i); else occ.add(i); st.sel = i; draw(); } else if (st.sel === i) go(2, pct(b)); else { st.sel = i; draw(); } }); }
      } else if (st.level === 2) {
        h('div', { class: 'hint' }, view, 'Two 32-bit masks say which of the 64 offsets are occupied. The slot is the count of lit bits below the selected one.');
        const row = (name, m, from) => { const w = h('div', { class: 'mono', style: 'font-size:12px' }, view, name); const gr = h('div', { class: 'lights wide32' }, w); for (let i = 0; i < 32; i++) { const b = h('button', { type: 'button', 'aria-label': name + ' bit ' + i, class: (((m >>> i) & 1) ? 'on ' : '') + (from + i === o ? 'sel' : '') }, gr); b.addEventListener('click', () => { st.sel = from + i; draw(); }); } };
        row('low (offsets 0 to 31)', low, 0); row('high (offsets 32 to 63)', high, 32);
        h('div', { class: 'mono pop', style: 'font-size:14px;margin-top:8px' }, view).innerHTML = occupied ? 'offset ' + o + ' is in <b>' + (o < 32 ? 'low' : 'high') + '</b>, bit ' + bit + '. ' + (o < 32 ? '' : 'All of low has ' + popcount(low) + ' lit bits, plus ') + 'lit bits below it: ' + popcount(word & below) + '. <mark>slot = ' + slot + '</mark>' : 'offset ' + o + ' is empty: nothing stored there.';
        const nx = btn(view, 'Zoom in to the tapes', 'go'); nx.style.marginTop = '10px'; nx.addEventListener('click', () => go(3, '50% 40%'));
      } else {
        const p = h('div', {}, view);
        if (offs.length < 8) {
          h('div', { class: 'hint' }, p, 'Fewer than 8 cells: the block keeps plain references, one object each.');
          const w = h('div', { style: 'display:flex;gap:6px;flex-wrap:wrap;margin-top:8px' }, p);
          offs.forEach((x, i) => { const v = sample(x); h('span', { class: 'puff', style: x === o ? 'background:var(--magenta);color:#fff' : '' }, w, i + ': ' + JSON.stringify(v.v ?? v.t)); });
        } else {
          const caps = offs.map((x) => { const v = sample(x); return { x, v, tpl: v.t === 'err' ? { name: v.ty, nodes: 2, numbers: 0, texts: 0, text: '{value:{kind:"error", type:"' + v.ty + '"}}' } : TPL[v.t] }; });
          const names = []; caps.forEach((c) => { if (!names.includes(c.tpl.name)) names.push(c.tpl.name); });
          const nums = caps.filter((c) => c.v.t === 'number'), texts = caps.filter((c) => c.v.t === 'text');
          const uni = caps.every((c) => c.tpl.numbers === caps[0].tpl.numbers && c.tpl.texts === caps[0].tpl.texts && c.tpl.nodes === caps[0].tpl.nodes);
          const lab = (t) => h('div', { class: 'hint', style: 'margin-top:8px' }, p, t);
          lab('template table: one shape per kind of value');
          names.forEach((n, i) => h('div', { class: 'mono', style: 'font-size:12px' }, p, 'T' + i + ' ' + caps.find((c) => c.tpl.name === n).tpl.text));
          lab('slot to template' + (names.length === 1 ? ' (one shared template)' : ''));
          const t1 = h('div', { class: 'tapecells' }, p); caps.forEach((c) => h('span', { class: c.x === o ? 'sel' : '' }, t1, 'T' + names.indexOf(c.tpl.name)));
          lab('number tape' + (nums.length > 8 ? ' (Float64Array)' : ''));
          const t2 = h('div', { class: 'tapecells' }, p); nums.forEach((c) => h('span', { class: c.x === o ? 'sel' : '' }, t2, String(c.v.v)));
          lab('text tape'); const t3 = h('div', { class: 'tapecells' }, p); if (texts.length) texts.forEach((c) => h('span', { class: c.x === o ? 'sel' : '', style: 'min-width:44px' }, t3, c.v.v)); else h('span', { style: 'border-style:dashed;color:var(--muted)' }, t3, 'empty');
          lab('starts: ' + (uni ? 'not needed, every slot has the same channel sizes' : 'Uint32Array of (number, text, object) starts per slot'));
        }
      }
      hint.textContent = st.level ? 'The pink cell is the same cell at every level. Shift-click flips a cell between occupied and empty.' : '';
    }
    few.addEventListener('click', () => { const on = few.getAttribute('aria-pressed') !== 'true'; few.setAttribute('aria-pressed', String(on)); st.occ[key(st.col, st.band)] = on ? new Set([2, 5, 9, 33]) : new Set([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 33, 40]); st.sel = on ? 5 : 5; if (st.level < 1) st.level = 1; st.reached = Math.max(st.reached, 1); st.dir = 'zin'; draw(); });
    kind.addEventListener('change', () => { st.kind = kind.value; draw(); });
    draw();
  };

  /* 9. expansion */
  OB.scenes.s9 = function (root) {
    const slots = [10, 20, 30, 40, 50, 60, 70, 80]; let sel = 2, cards = 0, live = null;
    const tape = h('div', {}, root);
    const bar = controls(root);
    const rm = btn(bar, 'read (remember)', 'go'), un = btn(bar, 'readUnobserved'), fd = btn(bar, 'field: value.value'), gc = btn(bar, 'Let garbage collection run');
    const area = h('div', { style: 'min-height:96px;display:flex;gap:14px;align-items:flex-start;flex-wrap:wrap' }, root);
    const counter = h('div', { class: 'badge' }, root, 'cards allocated: 0');
    h('div', { class: 'hint' }, root, 'Weak shelf: the codec keeps remembered cards by weak reference, so it never keeps them alive.');
    const shelf = h('div', { class: 'shelf', 'aria-label': 'weak shelf of 128 slots' }, root);
    for (let i = 0; i < 128; i++) h('i', {}, shelf);
    function drawTape() {
      tape.innerHTML = '<div class="panel"><h4>Packed slot: template T0 plus the number tape</h4><div class="mono" style="font-size:12px;margin-bottom:6px">T0 = {value:{kind:"number", value:n0}}</div><div class="tapecells">' + slots.map((v, i) => '<span data-i="' + i + '" class="' + (i === sel ? 'sel' : '') + '" tabindex="0" role="button" aria-label="slot ' + i + '" style="cursor:pointer">' + v + '</span>').join('') + '</div></div>';
      tape.querySelectorAll('[data-i]').forEach((b) => b.addEventListener('click', () => { sel = Number(b.dataset.i); live = null; drawTape(); }));
    }
    const note = (t) => { const d = h('div', { class: 'badge ' + 'mn' }, area, t); setTimeout(() => d.remove(), 2200 / OB.speed); };
    rm.addEventListener('click', () => {
      if (live && live.slot === sel && live.el.isConnected) { live.el.style.outline = '4px solid var(--mint)'; setTimeout(() => { live.el.style.outline = ''; }, 700); note('same card, no new allocation'); return; }
      const el = h('div', { class: 'puff card' }, area, JSON.stringify({ value: { kind: 'number', value: slots[sel] } })); el.style.fontSize = '14px';
      cards++; counter.textContent = 'cards allocated: ' + cards; live = { slot: sel, el };
      const idx = (sel * 17 + 5) % 128; shelf.children[idx].className = 'has'; live.idx = idx;
    });
    un.addEventListener('click', () => {
      const el = h('div', { class: 'puff card' }, area, JSON.stringify({ value: { kind: 'number', value: slots[sel] } }) + '  (not remembered)'); el.style.fontSize = '14px'; cards++; counter.textContent = 'cards allocated: ' + cards;
      setTimeout(() => el.classList.add('fade'), 600 / OB.speed); setTimeout(() => el.remove(), 1700 / OB.speed);
    });
    fd.addEventListener('click', () => {
      const c = tape.querySelector('.sel'); if (!c) return; c.style.transform = 'translateY(-8px)'; setTimeout(() => { c.style.transform = ''; }, 600);
      note('value ' + slots[sel] + ' read from the tape, no card'); });
    gc.addEventListener('click', () => {
      if (!live || !live.el.isConnected) { note('nothing remembered to collect'); return; }
      live.el.classList.add('fade'); const l = live; setTimeout(() => { l.el.remove(); shelf.children[l.idx].className = 'ghost'; }, 900 / OB.speed); live = null;
    });
    drawTape();
  };

  /* 10. interval tree */
  OB.scenes.s10 = function (root) {
    const LEAF = 6, BR = 4; let nid = 0, uid = 0;
    const mkLeaf = (entries) => ({ id: nid++, leaf: true, entries, children: [] });
    const mkBr = (children) => ({ id: nid++, leaf: false, entries: [], children });
    let tree = mkLeaf([]), fresh = new Set();
    const first = (n) => n.leaf ? n.entries[0] : first(n.children[0]);
    const bounds = (n) => n.leaf ? { top: Math.min(...n.entries.map((e) => e.top)), bottom: Math.max(...n.entries.map((e) => e.bottom)) } : (() => { const b = n.children.map(bounds); return { top: Math.min(...b.map((x) => x.top)), bottom: Math.max(...b.map((x) => x.bottom)) }; })();
    const cmp = (a, b) => a.top - b.top || a.bottom - b.bottom || a.id - b.id;
    function insert(n, e, path) {
      path.push(n.id);
      if (n.leaf) { let i = 0; while (i < n.entries.length && cmp(n.entries[i], e) < 0) i++; n.entries.splice(i, 0, e); if (n.entries.length > LEAF) { const right = mkLeaf(n.entries.splice(Math.floor(LEAF / 2))); fresh.add(right.id); return right; } return null; }
      let i = 1; while (i < n.children.length && cmp(first(n.children[i]), e) <= 0) i++;
      const r = insert(n.children[i - 1], e, path);
      if (r) { n.children.splice(i, 0, r); if (n.children.length > BR) { const right = mkBr(n.children.splice(Math.floor(BR / 2))); fresh.add(right.id); return right; } }
      return null;
    }
    function layout() {
      const pos = {}; let x = 0; const depthOf = (n) => n.leaf ? 1 : 1 + depthOf(n.children[0]);
      const D = depthOf(tree);
      (function place(n, d) {
        if (n.leaf) { const w = Math.max(60, n.entries.length * 40 + 12); pos[n.id] = { x: x + w / 2, y: 40 + (d - 1) * 110, w, n }; x += w + 16; return; }
        n.children.forEach((c) => place(c, d + 1));
        const xs = n.children.map((c) => pos[c.id].x); const cx = (Math.min(...xs) + Math.max(...xs)) / 2;
        pos[n.id] = { x: cx, y: 40 + (d - 1) * 110, w: 112, n };
      })(tree, 1);
      return { pos, W: Math.max(300, x), H: 40 + D * 110 };
    }
    const svg = s('svg', { role: 'img', 'aria-label': 'Interval tree of reads' }, root);
    const bar = controls(root); const ins = btn(bar, 'Insert a read', 'go'), ten = btn(bar, 'Insert 10'), rs = btn(bar, 'Reset');
    const lq = h('label', {}, bar, 'Row '); const q = h('input', { type: 'number', min: 1, max: 80, value: 30, style: 'width:70px' }, lq); const qb = btn(bar, 'Find readers');
    const msg = h('div', { class: 'badge' }, root, 'leaf holds up to 6 here (real: 256)');
    h('div', { class: 'hint' }, root, 'Demo sizes: leaf 6, branch 4. Real: leaf 128 to 256 (splits at 257), branch 32 to 64 (splits at 65).');
    let nodeEls = {};
    function draw(hl, dim, hit) {
      svg.textContent = ''; nodeEls = {};
      const { pos, W, H } = layout(); svg.setAttribute('viewBox', '0 0 ' + W + ' ' + H);
      (function edges(n) { if (!n.leaf) n.children.forEach((c) => { s('path', { d: 'M' + pos[n.id].x + ' ' + (pos[n.id].y + 22) + ' L' + pos[c.id].x + ' ' + (pos[c.id].y - 4), stroke: 'var(--ink)', 'stroke-width': 2, fill: 'none' }, svg); edges(c); }); })(tree);
      Object.values(pos).forEach(({ x, y, w, n }) => {
        const gg = s('g', { class: fresh.has(n.id) ? 'card' : '' }, svg);
        const lit = hl && hl.has(n.id), pruned = dim && dim.has(n.id);
        const r = s('rect', { x: x - w / 2, y: y - 4, width: w, height: n.leaf ? 40 : 26, rx: 9, style: 'fill:' + (fresh.has(n.id) ? 'var(--mint)' : lit ? 'var(--cyan)' : 'var(--card)') + ';stroke:var(--ink);stroke-width:2.5;opacity:' + (pruned ? 0.35 : 1) + ';filter:drop-shadow(0 4px 5px rgba(0,0,0,.25))' }, gg);
        if (n.leaf) n.entries.forEach((e, i) => { const t = s('text', { x: x - w / 2 + 8 + i * 40, y: y + 20, style: 'font-size:11px;font-family:var(--mono);font-weight:700;fill:' + (hit && hit.has(e.id) ? 'var(--magenta)' : 'var(--ink)') }, gg); t.textContent = e.top + '-' + e.bottom; });
        else { const b = bounds(n), t = s('text', { x, y: y + 13, 'text-anchor': 'middle', style: 'font-size:12px;font-family:var(--mono)' }, gg); t.textContent = 'rows ' + b.top + '-' + b.bottom; }
        nodeEls[n.id] = r;
      });
    }
    async function add(animate) {
      const top = 1 + Math.floor(Math.random() * 70), e = { id: uid++, top, bottom: top + Math.floor(Math.random() * 8) };
      fresh = new Set(); const path = [];
      if (animate && !OB.reduced) { const p = []; let n = tree; const probe = () => { p.push(n.id); if (!n.leaf) { let i = 1; while (i < n.children.length && cmp(first(n.children[i]), e) <= 0) i++; n = n.children[i - 1]; probe(); } }; if (tree.entries.length || !tree.leaf) probe(); for (const id of p) { draw(new Set([id])); await OB.sleep(350); } }
      const split = insert(tree, e, path);
      if (split) { tree = mkBr([tree, split]); fresh.add(tree.id); msg.textContent = 'page split: new page ' + split.id + (tree.children.length ? ', new root' : ''); } else msg.textContent = 'read ' + e.top + '-' + e.bottom + ' added';
      draw();
    }
    ins.addEventListener('click', () => add(true));
    ten.addEventListener('click', async () => { for (let i = 0; i < 10; i++) await add(false); });
    rs.addEventListener('click', () => { nid = 0; uid = 0; tree = mkLeaf([]); fresh = new Set(); msg.textContent = 'empty'; draw(); });
    qb.addEventListener('click', async () => {
      const r = Number(q.value), hl = new Set(), dim = new Set(), hit = new Set(); let visited = 0, pruned = 0;
      const walk = async (n) => {
        const b = n.leaf && !n.entries.length ? null : bounds(n);
        if (!b || r < b.top || r > b.bottom) { dim.add(n.id); pruned++; return; }
        hl.add(n.id); visited++; draw(hl, dim, hit); await OB.sleep(450);
        if (n.leaf) n.entries.forEach((e) => { if (r >= e.top && r <= e.bottom) hit.add(e.id); }); else for (const c of n.children) await walk(c);
      };
      await walk(tree); draw(hl, dim, hit); msg.textContent = 'row ' + r + ': visited ' + visited + ' page(s), skipped ' + pruned + ', ' + hit.size + ' reader(s)';
    });
    for (let i = 0; i < 14; i++) { const top = 1 + Math.floor(Math.random() * 70); const sp = insert(tree, { id: uid++, top, bottom: top + Math.floor(Math.random() * 8) }, []); if (sp) tree = mkBr([tree, sp]); }
    fresh = new Set();
    draw();
  };

  /* 11. map */
  OB.scenes.s11 = function (root) {
    const P = 'packages/workbook-runtime/src/';
    const stages = [
      ['compile', [['features/calculation.ts', 'planCompiledSheet'], ['internal/formula-program-compiler.ts', 'FormulaProgramCompiler'], ['internal/stored-formula-program.ts', 'StoredProgramCodec, InitialProgramBuilder']]],
      ['dirty', [['features/dirty-formulas.ts', 'createDirtyFormulaSelection'], ['internal/read-index.ts', 'intersectingReads']]],
      ['order', [['features/formula-order.ts', 'planFormulaOrder, collectFormulaDependencies, FormulaReferenceCursor'], ['internal/location-codec.ts', 'LocationCodec'], ['packages/core/src/cell-address.ts', 'packCellKey, packWorkbookCellKey']]],
      ['evaluate', [['features/calculation.ts', 'calculate, read, project'], ['features/calculation-reads.ts', 'CalculationReads'], ['internal/scalar-program-template.ts', 'scalarProgramTemplate'], ['packages/formula/src/evaluator.ts', 'evaluateScalarInstructions']]],
      ['reconcile', [['internal/dependency-trace.ts', 'captureNumericDependencyBatch, reuseNumericDependencyTrace'], ['internal/numeric-dependency-projection.ts', 'NumericDependencyProjection'], ['internal/read-index.ts', 'ReadIndexEditor, InitialReadIndexBuilder']]],
      ['publish', [['prepare-calculated-state.ts', 'planCalculatedState'], ['internal/command-coordinator.ts', 'prepare, publish call'], ['internal/version-store.ts', 'VersionStore']]],
      ['storage', [['internal/cell-store.ts', 'CellStore, CellEditor'], ['internal/cell-store-block.ts', 'blockSlot, hasBlockOffset'], ['internal/numeric-tree.ts', 'NumericTree'], ['internal/packed-graph.ts', 'PackedGraphCodec'], ['internal/packed-cell-codec.ts', 'PackedCellCodec'], ['internal/initial-calculated-projection.ts', 'InitialCalculatedProjection'], ['internal/calculated-scalar-fields.ts', 'calculatedScalarFields']]],
    ];
    const map = h('div', { class: 'map', style: 'display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:18px 14px' }, root);
    const detail = h('div', { class: 'panel mono', style: 'margin-top:14px;font-size:13px;min-height:48px' }, root, 'Focus a file to see its symbols.');
    stages.forEach(([name, files]) => {
      const col = h('div', { style: 'border-top:5px solid var(--ink);padding-top:12px;position:relative' }, map);
      const dot = h('span', { style: 'position:absolute;top:-13px;left:0;width:21px;height:21px;border-radius:50%;background:var(--yellow);border:3px solid var(--ink)' }, col);
      h('div', { style: 'font-weight:900;font-size:22px;margin-bottom:6px' }, col, name);
      files.forEach(([f, sym]) => {
        const b = h('button', { type: 'button', style: 'display:block;margin:0 0 5px;border-radius:8px;font-family:var(--mono);font-size:11px;font-weight:600;text-align:left;padding:3px 8px;max-width:100%;word-break:break-all', title: sym }, col, f.replace(/^packages\//, '').replace(/^workbook-runtime\/src\//, ''));
        const show = () => { detail.textContent = (f.startsWith('packages/') ? f : P + f) + ': ' + sym; };
        b.addEventListener('mouseenter', show); b.addEventListener('focus', show);
      });
    });
  };
})(window);
