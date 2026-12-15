/* Scenes 1-5: the pipeline as animation. */
(function (g) {
  'use strict';
  const S = g.Sim, OB = g.OB, h = OB.h, s = OB.s;
  OB.scenes = {};
  const copy = (o) => Object.assign({}, o);
  const btn = (parent, text, cls) => h('button', { type: 'button', class: cls || '' }, parent, text);
  const controls = (parent) => h('div', { class: 'controls' }, parent);

  /* 1. hero */
  OB.scenes.s1 = function (root) {
    let inputs = copy(OB.EX), base, pending = null;
    const grid = OB.GridView(root, { label: 'Live example grid with dependency wires', onClick: (l) => { if (inputs[l] && !inputs[l].startsWith('=')) { sel.value = l; val.value = inputs[l]; } } });
    const bar = controls(root);
    const lsel = h('label', {}, bar, 'Set '); const sel = h('select', { 'aria-label': 'cell to change' }, lsel);
    ['A1', 'A2'].forEach((c) => h('option', {}, sel, c));
    const lval = h('label', {}, bar, 'to '); const val = h('input', { type: 'number', value: '5', style: 'width:80px', 'aria-label': 'new value' }, lval);
    const go = btn(bar, 'Replay', 'go');
    const ls = h('label', {}, bar, 'Speed '); const sp = h('input', { type: 'range', min: '0.5', max: '3', step: '0.25', value: '1', 'aria-label': 'animation speed' }, ls);
    sp.addEventListener('input', () => { OB.speed = Number(sp.value); });
    h('div', { class: 'hint' }, root, 'Click A1 or A2, type a number, replay. Wires point from what a formula reads into the formula.');
    function reset() { base = S.openBaseline(inputs); grid.setInputs(inputs); grid.clearStates(); grid.clearStrips(); grid.setValues(base.values, false); grid.drawWires(base.traces); }
    function commit() { if (pending) { inputs[pending.cell] = pending.text; pending = null; reset(); } }
    function play(cell, text) {
      commit();
      if (!(text !== '' && !Number.isNaN(Number(text)))) return;
      const res = S.simulate({ scenario: 'edit', mode: 'optimized', inputs, baseline: base, edit: { cell, text } });
      pending = { cell, text };
      grid.setInputs(Object.assign({}, inputs, { [cell]: text }));
      OB.play(grid, res.events, { particles: true, done: () => { go.disabled = false; } });
    }
    go.addEventListener('click', () => play(sel.value, val.value));
    reset();
    setTimeout(() => play('A1', '5'), 700);
  };

  /* 2. dirty selection through the reverse index */
  OB.scenes.s2 = function (root) {
    const base = S.openBaseline(OB.EX);
    let token = 0;
    const info = h('div', { class: 'controls' }, root); const badge = h('span', { class: 'badge' }, info, 'no probe yet');
    const grid = OB.GridView(root, { label: 'Read areas registered in the reverse index', onClick: (l) => probe(l) });
    grid.setInputs(OB.EX); grid.setValues(base.values, false);
    const seen = {};
    const rects = base.index.map((e) => {
      const key = e.top + ',' + e.left, k = seen[key] = (seen[key] ?? -1) + 1, b = grid.rectBox(e), d = 5 + k * 5;
      const r = s('rect', { x: b.x + d, y: b.y + d, width: Math.max(8, b.w - 2 * d), height: Math.max(8, b.h - 2 * d), rx: 6, class: 'rr' }, grid.over);
      const t = s('text', { x: b.x + b.w - d - 3, y: b.y + d + 10, 'text-anchor': 'end', class: 'chip' }, grid.over); t.textContent = e.owner;
      t.setAttribute('style', 'font-weight:800;pointer-events:none');
      return { e, r };
    });
    const row = controls(root); const b1 = btn(row, 'Probe A1', 'go'); const b2 = btn(row, 'Probe B1');
    h('span', { class: 'hint' }, row, 'Or click any cell.');
    b1.addEventListener('click', () => probe('A1')); b2.addEventListener('click', () => probe('B1'));
    const inRect = (e, l) => { const c = grid.cells[l]; return c.row >= e.top && c.row <= e.bottom && c.col >= e.left && c.col <= e.right; };
    async function probe(l) {
      const my = ++token; grid.clearStates(); rects.forEach((x) => x.r.classList.remove('lit'));
      const dirty = new Set(); let frontier = [l], hop = 0;
      if (base.programs[l]) { dirty.add(l); grid.setState(l, 'dirty focus'); } else grid.setState(l, 'focus');
      badge.textContent = 'probe on ' + l;
      while (frontier.length && token === my) {
        hop++; const next = [];
        for (const f of frontier) {
          const p = grid.point(grid.center(f).x, grid.center(f).y, 'particle');
          if (!OB.reduced) p.animate([{ transform: 'translateY(-40px)', opacity: 0 }, { transform: 'translateY(0)', opacity: 1 }], { duration: 400 / OB.speed });
          setTimeout(() => p.remove(), OB.reduced ? 0 : 1100 / OB.speed);
          for (const x of rects) if (inRect(x.e, f)) {
            x.r.classList.add('lit');
            if (!dirty.has(x.e.owner)) { dirty.add(x.e.owner); next.push(x.e.owner); grid.setState(x.e.owner, 'dirty'); }
          }
        }
        badge.textContent = 'hop ' + hop + ': ' + dirty.size + ' formula' + (dirty.size === 1 ? '' : 's') + ' dirty';
        await OB.sleep(950); rects.forEach((x) => x.r.classList.remove('lit'));
        frontier = next;
      }
      if (token === my) badge.textContent = dirty.size ? 'done after ' + (hop - 1 || 1) + ' hop' + (hop - 1 > 1 ? 's' : '') + ': ' + dirty.size + ' dirty' : 'nothing reads ' + l;
    }
    setTimeout(() => {}, 0);
  };

  /* 3. ordering */
  OB.scenes.s3 = function (root) {
    let cycle = false, steps = [], i = 0, running = false, token = 0, base, grid, cursor;
    const wrap = h('div', { style: 'display:flex;gap:18px;flex-wrap:wrap;align-items:flex-start' }, root);
    const gcol = h('div', { style: 'flex:1 1 380px;min-width:0' }, wrap);
    const tower = h('div', { class: 'stack', 'aria-label': 'stack' }, wrap);
    const queue = h('div', { class: 'queue', 'aria-label': 'order queue' }, root);
    const bar = controls(root); const play = btn(bar, 'Play', 'go'); const step = btn(bar, 'Step'); const reset = btn(bar, 'Reset');
    const cyc = btn(bar, 'Add a cycle', 'tog'); cyc.setAttribute('aria-pressed', 'false');
    const note = h('div', { class: 'hint' }, root, '');
    function build() {
      token++; running = false; i = 0; gcol.textContent = ''; tower.textContent = ''; queue.textContent = ''; note.textContent = '';
      const inputs = copy(OB.EX); if (cycle) inputs.A2 = '=C2';
      base = S.openBaseline(inputs);
      grid = OB.GridView(gcol, { label: 'Dependency walk' }); grid.setInputs(inputs); grid.setValues(Object.fromEntries(Object.entries(base.values).filter(([k]) => !base.programs[k])), false); grid.drawWires(base.traces);
      const labels = Object.keys(base.programs); labels.forEach((l) => grid.setState(l, 'dirty'));
      cursor = grid.point(0, 0, 'particle'); cursor.setAttribute('r', 10); cursor.style.opacity = 0;
      for (let k = 0; k < labels.length; k++) h('div', { class: 'slot' }, queue, String(k + 1));
      steps = dfs(base.programs, grid);
    }
    function dfs(programs, grid) {
      const labels = Object.keys(programs).sort((a, b) => { const p = S.parseLabel(a), q = S.parseLabel(b); return p.row - q.row || p.col - q.col; });
      const st = {}, out = [], deps = (l) => {
        const res = []; (programs[l].references || []).forEach((r) => {
          labels.forEach((o) => { const p = S.parseLabel(o); if (p.row >= r.top && p.row <= r.bottom && p.col >= r.left && p.col <= r.right && !res.includes(o)) res.push(o); });
        }); return res;
      };
      let rank = 0; const stack = [];
      for (const root0 of labels) {
        if (st[root0]) continue;
        st[root0] = 1; stack.push({ l: root0, d: deps(root0), n: 0 }); out.push({ t: 'push', l: root0, stack: stack.map((f) => f.l) });
        while (stack.length) {
          const f = stack[stack.length - 1];
          if (f.n < f.d.length) {
            const d = f.d[f.n++];
            if (!st[d]) { st[d] = 1; stack.push({ l: d, d: deps(d), n: 0 }); out.push({ t: 'push', l: d, parent: f.l, stack: stack.map((x) => x.l) }); }
            else if (st[d] === 1) out.push({ t: 'skip', l: f.l, to: d, stack: stack.map((x) => x.l) });
          } else { stack.pop(); st[f.l] = 2; out.push({ t: 'finish', l: f.l, rank: rank++, stack: stack.map((x) => x.l) }); }
        }
      }
      return out;
    }
    async function doStep() {
      if (i >= steps.length) return false;
      const e = steps[i++], c = grid.center(e.l);
      cursor.style.opacity = 1; cursor.setAttribute('cx', c.x); cursor.setAttribute('cy', c.y);
      tower.textContent = ''; e.stack.forEach((l) => h('div', {}, tower, l));
      Object.keys(base.programs).forEach((l) => { const cls = grid.cells[l].g.getAttribute('class'); grid.setState(l, cls.includes('done') ? 'done' : (e.stack.includes(l) ? 'dirty focus' : 'dirty')); });
      if (e.t === 'push' && e.parent) { note.textContent = e.parent + ' needs ' + e.l + ' first.'; grid.hot(e.parent, e.l, 600); }
      else if (e.t === 'push') note.textContent = 'Start at ' + e.l + '.';
      else if (e.t === 'skip') { note.textContent = e.to + ' is already on the stack: skipped. Evaluation will flag the cycle.'; grid.hot(e.l, e.to, 700); }
      else { grid.setState(e.l, 'done focus'); queue.children[e.rank].className = 'slot full'; queue.children[e.rank].textContent = e.l; note.textContent = e.l + ' is finished: slot ' + (e.rank + 1) + '.'; }
      if (i >= steps.length) {
        Object.keys(base.programs).forEach((l) => grid.setState(l, 'done'));
        if (cycle) { const r = S.simulate({ scenario: 'open', mode: 'normal', inputs: Object.assign(copy(OB.EX), { A2: '=C2' }) }); grid.setValues(r.state.values, true); note.textContent = 'Evaluation found the loop: its members show #CYCLE!.'; }
      }
      return true;
    }
    async function run() {
      if (running) return; running = true; const my = token;
      if (OB.reduced) { while (await doStep()); running = false; return; }
      while (running && token === my && await doStep()) await OB.sleep(850);
      running = false;
    }
    play.addEventListener('click', run);
    step.addEventListener('click', () => { running = false; doStep(); });
    reset.addEventListener('click', build);
    cyc.addEventListener('click', () => { cycle = !cycle; cyc.setAttribute('aria-pressed', String(cycle)); cyc.textContent = cycle ? 'Remove the cycle' : 'Add a cycle'; build(); });
    build();
  };

  /* 4. evaluate and listen to reads */
  OB.scenes.s4 = function (root) {
    const base = S.openBaseline(OB.EX);
    const grid = OB.GridView(root, { label: 'Evaluation with recorded reads', cw: 104, ch: 74 });
    grid.setInputs(OB.EX); grid.setValues(base.values, false); grid.drawWires(base.traces);
    const bar = controls(root); const go = btn(bar, 'Play', 'go');
    const lv = h('label', {}, bar, 'A1 becomes '); const val = h('input', { type: 'number', value: '5', style: 'width:80px' }, lv);
    h('div', { class: 'hint' }, root, 'Magenta chips under a cell are the reads recorded for that formula.');
    function play() {
      grid.clearStates(); grid.clearStrips(); grid.setValues(base.values, false);
      const res = S.simulate({ scenario: 'edit', mode: 'optimized', inputs: OB.EX, baseline: base, edit: { cell: 'A1', text: String(Number(val.value)) } });
      const ev = res.events.filter((e) => e.phase === 4);
      grid.setInputs(Object.assign({}, OB.EX, { A1: val.value }));
      OB.play(grid, ev, { particles: true, strips: true });
    }
    go.addEventListener('click', play);
  };

  /* 4b. reconcile */
  OB.scenes.s4b = function (root) {
    const base = S.openBaseline(OB.EX);
    const bar = controls(root);
    const a = btn(bar, 'Edit A1 to 5', 'go'), c = btn(bar, 'Rewrite C1 as =A2+B1');
    const badge = h('span', { class: 'badge' }, bar, 'index edits: 0');
    const rows = h('div', { style: 'display:flex;flex-direction:column;gap:8px' }, root);
    let token = 0;
    const chips = (list, cls, gone) => (list.length ? list : []).map((r) => '<span class="puff" style="animation:none;box-shadow:none;border-color:var(--magenta);' + (gone ? 'text-decoration:line-through;opacity:.6;' : '') + '">' + OB.rect(r) + '</span>').join(' ');
    async function run(edit) {
      const my = ++token; rows.textContent = '';
      const res = S.simulate({ scenario: 'edit', mode: 'optimized', inputs: OB.EX, baseline: base, edit });
      badge.textContent = 'index edits: ' + res.counters.indexEdits;
      for (const e of res.events.filter((x) => x.reconcile)) {
        if (token !== my) return;
        const o = e.focus, oldT = base.traces[o] || [], newT = res.state.traces[o] || [];
        const same = (x, y) => x.top === y.top && x.left === y.left && x.bottom === y.bottom && x.right === y.right;
        const removed = oldT.filter((x) => !newT.some((y) => same(x, y))), added = newT.filter((y) => !oldT.some((x) => same(x, y)));
        const kept = e.reconcile === 'kept';
        const r = h('div', { class: 'panel', style: 'display:grid;grid-template-columns:50px 1fr 1fr 110px;gap:8px;align-items:center;border-color:' + (kept ? 'var(--ink)' : 'var(--magenta)') }, rows);
        r.innerHTML = '<b>' + o + '</b><div>old: ' + chips(oldT.filter((x) => !removed.includes(x)), '', false) + ' ' + chips(removed, '', true) + '</div><div>new: ' + chips(newT, '', false) + '</div><span class="badge ' + (kept ? 'mn' : 'mg') + '">' + (kept ? 'kept' : 'resealed') + '</span>';
        await OB.sleep(kept ? 600 : 1100);
      }
    }
    a.addEventListener('click', () => run({ cell: 'A1', text: '5' }));
    c.addEventListener('click', () => run({ cell: 'C1', text: '=A2+B1' }));
    run({ cell: 'C1', text: '=A2+B1' });
  };

  /* 5. publish */
  OB.scenes.s5 = function (root) {
    const base = S.openBaseline(OB.EX);
    const res = S.simulate({ scenario: 'edit', mode: 'optimized', inputs: OB.EX, baseline: base, edit: { cell: 'A1', text: '5' } });
    const bar = controls(root); const prep = btn(bar, 'Prepare the edit', 'go'), pub = btn(bar, 'Publish'), again = btn(bar, 'Again');
    pub.disabled = true;
    const wrap = h('div', { class: 'pubwrap' }, root);
    const table = (vals, other) => '<table>' + [0, 1, 2, 3].map((r) => '<tr>' + ['A', 'B', 'C', 'D'].map((c) => { const l = c + (r + 1), v = vals[l]; return '<td' + (other && other[l] !== v ? ' class="chg"' : '') + '>' + OB.fmt(v) + '</td>'; }).join('') + '</tr>').join('') + '</table>';
    const oldS = h('div', { class: 'sheet old', style: 'left:14%;top:200px' }, wrap);
    const newS = h('div', { class: 'sheet cand', style: 'left:22%;top:30px;opacity:0' }, wrap);
    const ptr = h('div', { class: 'ptr' }, wrap); const ptrl = h('div', { class: 'ptrlab' }, wrap, 'current');
    function init() {
      oldS.innerHTML = '<h5>version 1</h5>' + table(base.values); oldS.className = 'sheet old'; oldS.style.opacity = 1;
      newS.style.opacity = 0; newS.className = 'sheet cand'; newS.innerHTML = '<h5>candidate (not visible yet)</h5>' + table(res.state.values, base.values);
      ptr.style.transform = 'rotate(8deg)'; prep.disabled = false; pub.disabled = true;
    }
    prep.addEventListener('click', () => { newS.style.opacity = 1; prep.disabled = true; pub.disabled = false; });
    pub.addEventListener('click', () => {
      ptr.style.transform = 'rotate(-26deg)'; pub.disabled = true;
      newS.className = 'sheet'; newS.querySelector('h5').textContent = 'version 2 (current)'; oldS.querySelector('h5').textContent = 'version 1 (old snapshots still read this)'; oldS.style.opacity = .55;
    });
    again.addEventListener('click', init);
    init();
  };
})(window);
