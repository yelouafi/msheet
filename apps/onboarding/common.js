/* Shared helpers for the explorable scenes. Classic script; defines window.OB. */
(function (g) {
  'use strict';
  const S = g.Sim, NS = 'http://www.w3.org/2000/svg';
  const OB = g.OB = {};
  OB.reduced = !!(g.matchMedia && g.matchMedia('(prefers-reduced-motion: reduce)').matches);
  OB.speed = 1;
  OB.EX = { A1: '1', A2: '2', B1: '=A1+A2', C1: '=B1*2', C2: '=SUM(A1:B1)', D1: '=C1+1', D2: '=D1+1', D3: '=D2+1', D4: '=D3*2' };
  OB.sleep = (ms) => new Promise((r) => setTimeout(r, OB.reduced ? 0 : ms / OB.speed));
  OB.s = (tag, attrs, parent) => {
    const e = document.createElementNS(NS, tag);
    for (const k in (attrs || {})) e.setAttribute(k, attrs[k]);
    if (parent) parent.appendChild(e);
    return e;
  };
  OB.h = (tag, attrs, parent, text) => {
    const e = document.createElement(tag);
    for (const k in (attrs || {})) e.setAttribute(k, attrs[k]);
    if (text !== undefined) e.textContent = text;
    if (parent) parent.appendChild(e);
    return e;
  };
  OB.rect = (r) => (r.top === r.bottom && r.left === r.right) ? S.label(r.top, r.left) : S.label(r.top, r.left) + ':' + S.label(r.bottom, r.right);
  OB.fmt = (v) => v === null || v === undefined ? '' : typeof v === 'number' ? String(Math.round(v * 100) / 100) : String(v);
  OB.tweenText = (el, from, to, ms) => {
    if (OB.reduced || typeof from !== 'number' || typeof to !== 'number' || from === to) { el.textContent = OB.fmt(to); return; }
    const t0 = performance.now(), dur = ms / OB.speed;
    const step = (t) => {
      const k = Math.min(1, (t - t0) / dur);
      el.textContent = OB.fmt(from + (to - from) * k);
      if (k < 1) requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  };
  OB.legend = () => '';

  /* ---- the example grid as SVG ---- */
  OB.GridView = function (container, opts) {
    opts = opts || {};
    const COLS = opts.cols || 4, ROWS = opts.rows || 4, CW = opts.cw || 104, CH = opts.ch || 72, X0 = 28, Y0 = 22;
    const W = X0 + COLS * CW + 6, H = Y0 + ROWS * CH + 6;
    const svg = OB.s('svg', { viewBox: '0 0 ' + W + ' ' + H, role: 'img', 'aria-label': opts.label || 'Example spreadsheet grid' }, container);
    const defs = OB.s('defs', {}, svg);
    const mk = OB.s('marker', { id: 'ar' + (OB._n = (OB._n || 0) + 1), viewBox: '0 0 10 10', refX: 9, refY: 5, markerWidth: 7, markerHeight: 7, orient: 'auto-start-reverse' }, defs);
    OB.s('path', { d: 'M0 0 L10 5 L0 10 z', fill: 'context-stroke' }, mk);
    const markerId = mk.getAttribute('id');
    const cellLayer = OB.s('g', {}, svg), under = OB.s('g', { 'pointer-events': 'none' }, svg), over = OB.s('g', { 'pointer-events': 'none' }, svg), top = OB.s('g', { 'pointer-events': 'none' }, svg);
    const grid = { svg, over, top, under, CW, CH, X0, Y0, cells: {}, wires: [], shown: {}, token: 0, W, H };
    for (let c = 0; c < COLS; c++) { const t = OB.s('text', { x: X0 + c * CW + CW / 2, y: 15, 'text-anchor': 'middle', class: 'hdr' }, cellLayer); t.textContent = S.colToLetter(c); }
    for (let r = 0; r < ROWS; r++) { const t = OB.s('text', { x: 14, y: Y0 + r * CH + CH / 2 + 4, 'text-anchor': 'middle', class: 'hdr' }, cellLayer); t.textContent = r + 1; }
    for (let r = 0; r < ROWS; r++) for (let c = 0; c < COLS; c++) {
      const l = S.label(r, c), gg = OB.s('g', { class: 'cell' + (opts.onClick ? ' clickable' : ''), tabindex: opts.onClick ? 0 : -1, role: opts.onClick ? 'button' : 'presentation', 'aria-label': 'cell ' + l }, cellLayer);
      const x = X0 + c * CW, y = Y0 + r * CH;
      const rect = OB.s('rect', { x: x + 2, y: y + 2, width: CW - 4, height: CH - 4, rx: 8 }, gg);
      const val = OB.s('text', { x: x + CW / 2, y: y + 30, 'text-anchor': 'middle', class: 'val' }, gg);
      const frm = OB.s('text', { x: x + CW / 2, y: y + 46, 'text-anchor': 'middle', class: 'frm' }, gg);
      const strip = OB.s('g', { class: 'strip' }, gg);
      grid.cells[l] = { g: gg, rect, val, frm, strip, row: r, col: c };
      if (opts.onClick) {
        gg.addEventListener('click', () => opts.onClick(l));
        gg.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); opts.onClick(l); } });
      }
    }
    grid.center = (l) => { const c = grid.cells[l]; return { x: X0 + c.col * CW + CW / 2, y: Y0 + c.row * CH + CH / 2 }; };
    grid.rectCenter = (r) => ({ x: X0 + (r.left + r.right + 1) * CW / 2, y: Y0 + (r.top + r.bottom + 1) * CH / 2 });
    grid.rectBox = (r) => ({ x: X0 + r.left * CW + 2, y: Y0 + r.top * CH + 2, w: (r.right - r.left + 1) * CW - 4, h: (r.bottom - r.top + 1) * CH - 4 });
    grid.setInputs = (inputs) => {
      for (const l in grid.cells) grid.cells[l].frm.textContent = inputs[l] && inputs[l].startsWith('=') ? inputs[l] : '';
    };
    grid.setValue = (l, v, animate) => {
      const el = grid.cells[l].val, prev = grid.shown[l];
      if (prev === v) return;
      grid.shown[l] = v;
      if (animate) OB.tweenText(el, prev, v, 420); else el.textContent = OB.fmt(v);
    };
    grid.setValues = (values, animate) => { for (const l in grid.cells) grid.setValue(l, values[l] === undefined ? null : values[l], animate); };
    grid.setState = (l, cls) => { grid.cells[l].g.setAttribute('class', 'cell' + (opts.onClick ? ' clickable' : '') + (cls ? ' ' + cls : '')); };
    grid.clearStates = () => { for (const l in grid.cells) grid.setState(l, ''); };
    grid.setStrip = (l, items) => {
      const c = grid.cells[l], x = X0 + c.col * CW, y = Y0 + c.row * CH;
      c.strip.textContent = '';
      let cx = x + 6;
      items.forEach((t) => {
        const w = 7 + t.length * 6;
        OB.s('rect', { x: cx, y: y + CH - 20, width: w, height: 13, rx: 4 }, c.strip);
        const tx = OB.s('text', { x: cx + w / 2, y: y + CH - 10.5, 'text-anchor': 'middle' }, c.strip); tx.textContent = t;
        cx += w + 3;
      });
    };
    grid.clearStrips = () => { for (const l in grid.cells) grid.cells[l].strip.textContent = ''; };
    /* wires: one arrow per observed read, drawn from the read area to its owner */
    grid.drawWires = (traces) => {
      under.textContent = ''; grid.wires = [];
      let n = 0;
      for (const owner in traces) for (const r of traces[owner]) {
        const a = grid.rectCenter(r), b = grid.center(owner);
        let dx = b.x - a.x, dy = b.y - a.y; const len = Math.hypot(dx, dy) || 1;
        if (len < 4) continue;
        const ux = dx / len, uy = dy / len, sx = a.x + ux * 10, sy = a.y + uy * 10, ex = b.x - ux * 34, ey = b.y - uy * 26;
        const bow = (len < 130 ? 0.45 : 0.26) * len * ((n++ % 2) ? 1 : -1);
        const mx = (sx + ex) / 2 - uy * bow * 0.5, my = (sy + ey) / 2 + ux * bow * 0.5;
        const p = OB.s('path', { d: 'M' + sx + ' ' + sy + ' Q' + mx + ' ' + my + ' ' + ex + ' ' + ey, class: 'wire', 'marker-end': 'url(#' + markerId + ')' }, under);
        grid.wires.push({ owner, r, path: p, a, b });
      }
    };
    const contains = (r, l) => { const c = grid.cells[l]; return c.row >= r.top && c.row <= r.bottom && c.col >= r.left && c.col <= r.right; };
    grid.wiresFor = (owner, src) => grid.wires.filter((w) => w.owner === owner && contains(w.r, src));
    grid.hot = async (owner, src, ms) => {
      const ws = grid.wiresFor(owner, src);
      ws.forEach((w) => w.path.classList.add('hot'));
      await OB.sleep(ms || 500);
      ws.forEach((w) => w.path.classList.remove('hot'));
    };
    grid.fly = async (wire, ms) => {
      if (OB.reduced || !wire) return;
      const p = OB.s('circle', { r: 6, class: 'particle' }, top), len = wire.path.getTotalLength(), t0 = performance.now(), dur = (ms || 500) / OB.speed;
      await new Promise((res) => {
        const step = (t) => {
          const k = Math.min(1, (t - t0) / dur), pt = wire.path.getPointAtLength(len * k);
          p.setAttribute('cx', pt.x); p.setAttribute('cy', pt.y);
          if (k < 1) requestAnimationFrame(step); else res();
        };
        requestAnimationFrame(step);
      });
      p.remove();
    };
    grid.point = (x, y, cls) => OB.s('circle', { cx: x, cy: y, r: 8, class: cls || 'particle' }, top);
    return grid;
  };

  /* ---- replay a sim event stream on a grid ---- */
  const delays = { 1: 260, 2: 520, 3: 380, 4: 360, 5: 420, 6: 600 };
  OB.applyEvent = (grid, e, o) => {
    for (const l in grid.cells) {
      const st = e.states[l];
      grid.setState(l, (st === 'evaluating' ? 'eval' : st === 'done' ? 'done' : e.dirty.includes(l) ? 'dirty' : '') + (e.focus === l ? ' focus' : ''));
    }
    for (const l in e.values) if (e.values[l] !== undefined) grid.setValue(l, e.values[l], true);
    if (o && o.strips) for (const l in grid.cells) grid.setStrip(l, (e.reads[l] || []).map(OB.rect));
  };
  OB.play = async (grid, events, o) => {
    o = o || {};
    const my = ++grid.token;
    if (OB.reduced) { const last = events[events.length - 1]; OB.applyEvent(grid, last, o); if (o.done) o.done(); return; }
    for (const e of events) {
      if (grid.token !== my) return;
      OB.applyEvent(grid, e, o);
      if (o.onEvent) o.onEvent(e);
      if (e.from && e.focus && e.phase === 2) { grid.hot(e.focus, e.from, 500); }
      if (e.readRect && e.reader) {
        const src = S.label(e.readRect.top, e.readRect.left);
        const w = grid.wiresFor(e.reader, src)[0];
        if (o.particles && w) await grid.fly(w, 450);
      }
      await OB.sleep(delays[e.phase] || 350);
    }
    if (grid.token === my && o.done) o.done();
  };
})(window);
