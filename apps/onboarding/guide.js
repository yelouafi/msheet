/* Figures for guide.html. Reuses sim.js (teaching model) and common.js (GridView). */
(function () {
  'use strict';
  const S = window.Sim, OB = window.OB;
  const base = S.openBaseline(OB.EX);
  const FORMULAS = Object.keys(base.programs);
  function grid(el, o) {
    o = o || {};
    const g = OB.GridView(el, { cw: 86, ch: o.ch || 62, label: o.label });
    g.setInputs(OB.EX); g.setValues(base.values, false);
    if (o.wires) g.drawWires(base.traces);
    for (const l in (o.states || {})) g.setState(l, o.states[l]);
    for (const l in (o.values || {})) g.setValue(l, o.values[l], false);
    return g;
  }
  const figs = {
    plain: (el) => grid(el, { label: 'The running example' }),
    wires: (el) => grid(el, { wires: true, label: 'The example with read edges' }),
    dirty: (el) => { const st = { A1: 'focus' }; ['B1', 'C1', 'C2', 'D1', 'D2', 'D3', 'D4'].forEach((l) => { st[l] = 'dirty'; }); grid(el, { wires: true, states: st, label: 'Dirty cells after editing A1' }); },
    rects: (el) => {
      const g = grid(el, { label: 'Read areas in the reverse index' }), seen = {};
      base.index.forEach((e) => {
        const key = e.top + ',' + e.left, k = seen[key] = (seen[key] ?? -1) + 1, b = g.rectBox(e), d = 5 + k * 5;
        OB.s('rect', { x: b.x + d, y: b.y + d, width: Math.max(8, b.w - 2 * d), height: Math.max(8, b.h - 2 * d), rx: 6, class: 'rr' }, g.over);
        const t = OB.s('text', { x: b.x + b.w - d - 3, y: b.y + d + 10, 'text-anchor': 'end', class: 'chip', style: 'font-weight:800' }, g.over); t.textContent = e.owner;
      });
    },
    order: (el) => {
      const ranks = { B1: 1, C1: 2, D1: 3, C2: 4, D2: 5, D3: 6, D4: 7 };
      const g = grid(el, { wires: true, label: 'Evaluation order' });
      for (const l in ranks) { g.setState(l, 'done'); g.cells[l].val.textContent = '#' + ranks[l]; }
    },
    reads: (el) => {
      const g = grid(el, { wires: false, ch: 74, label: 'Recorded reads under each formula' });
      g.setStates = null; for (const l of FORMULAS) { g.setState(l, 'done'); g.setStrip(l, (base.traces[l] || []).map(OB.rect)); }
    },
    ribbon: (el) => {
      const W = 53 * 15 + 4, svg = OB.s('svg', { viewBox: '0 0 ' + W + ' 66', role: 'img', 'aria-label': '53-bit key: 19 sheet bits, 20 row bits, 14 column bits' }, el);
      let x = 2; const segs = [[19, 'sheet ordinal', 0.1], [20, 'row', 0.22], [14, 'column', 0.1]];
      segs.forEach(([n, name, a], i) => {
        OB.s('rect', { x: x - 1, y: 0, width: n * 15 + 1, height: 40, rx: 6, fill: 'currentColor', 'fill-opacity': a, stroke: 'currentColor', 'stroke-opacity': .5 }, svg);
        for (let b = 0; b < n; b++) OB.s('rect', { x: x + b * 15 + 2, y: 8, width: 11, height: 24, rx: 3, fill: 'none', stroke: 'currentColor', 'stroke-width': 1.2 }, svg);
        const t = OB.s('text', { x: x + n * 15 / 2, y: 58, 'text-anchor': 'middle', style: 'font-size:15px;font-weight:800;font-family:var(--head)' }, svg); t.textContent = name + ', ' + n + ' bits';
        x += n * 15 + 2;
      });
    },
    masks: (el) => {
      const occ = new Set([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 33, 40]), sel = 40;
      const svg = OB.s('svg', { viewBox: '0 0 560 108', role: 'img', 'aria-label': 'Two 32-bit occupancy masks of one block' }, el);
      [['low (offsets 0 to 31)', 0], ['high (offsets 32 to 63)', 32]].forEach(([name, from], r) => {
        const t = OB.s('text', { x: 0, y: 14 + r * 52, style: 'font-size:12px;font-family:var(--mono)' }, svg); t.textContent = name;
        for (let i = 0; i < 32; i++) {
          const on = occ.has(from + i), me = from + i === sel;
          OB.s('rect', { x: i * 17.5, y: 22 + r * 52, width: 15, height: 24, rx: 4, fill: me ? 'var(--magenta)' : on ? 'currentColor' : 'none', 'fill-opacity': on && !me ? .2 : 1, stroke: me ? 'var(--magenta)' : on ? 'currentColor' : 'var(--muted)', 'stroke-width': 1.6, 'stroke-dasharray': on ? '0' : '3 2' }, svg);
        }
      });
    },
    tree: (el) => {
      const svg = OB.s('svg', { viewBox: '0 0 560 190', role: 'img', 'aria-label': 'A small interval tree' }, el);
      const leaves = [['1-3', '4-5', '5-11'], ['13-18', '17-21', '20-23'], ['27-30', '29-35', '31-37'], ['40-46', '44-50', '51-57']];
      const lx = [10, 150, 290, 430];
      OB.s('rect', { x: 200, y: 6, width: 160, height: 30, rx: 9, fill: 'var(--card)', stroke: 'currentColor', 'stroke-width': 2 }, svg).setAttribute('style', 'filter:drop-shadow(0 3px 4px rgba(0,0,0,.25))');
      let t = OB.s('text', { x: 280, y: 26, 'text-anchor': 'middle', style: 'font-size:13px;font-family:var(--mono)' }, svg); t.textContent = 'rows 1-57';
      leaves.forEach((l, i) => {
        OB.s('path', { d: 'M280 36 L' + (lx[i] + 60) + ' 120', stroke: 'currentColor', 'stroke-width': 1.6, fill: 'none' }, svg);
        const hot = i === 2;
        OB.s('rect', { x: lx[i], y: 120, width: 120, height: 56, rx: 9, fill: hot ? 'var(--cyan)' : 'var(--card)', stroke: 'currentColor', 'stroke-width': 2, 'stroke-opacity': hot ? 1 : .5 }, svg);
        l.forEach((e, j) => { const tx = OB.s('text', { x: lx[i] + 60, y: 140 + j * 15, 'text-anchor': 'middle', style: 'font-size:12px;font-family:var(--mono);font-weight:700;fill:' + (hot && j === 1 ? 'var(--magenta)' : '#1B2A33') }, svg); tx.textContent = e; if (!hot) tx.setAttribute('style', tx.getAttribute('style').replace('#1B2A33', 'currentColor')); });
      });
    },
  };
  document.querySelectorAll('[data-fig]').forEach((el) => { try { figs[el.dataset.fig](el); } catch (e) { console.error('figure', el.dataset.fig, e); } });
})();
