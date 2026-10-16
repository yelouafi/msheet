/* Teaching model of packages/workbook-runtime formula evaluation.
 * NOT the real engine: a small re-implementation of the algorithm's SHAPE
 * (see README.md and the "Teaching model" notes on the page). Classic script,
 * no modules, so it works from file://. Exposes window.Sim. */
(function (g) {
  'use strict';

  /* ---- constants copied from packages/core/src/cell-address.ts ---- */
  const MAX_ROWS = 2 ** 20, MAX_COLS = 2 ** 14, MAX_SHEET_COUNT = 2 ** 19, CELL_KEY_SPACE = 2 ** 34;

  function colToLetter(col) {
    let r = '', c = col;
    while (c >= 0) { r = String.fromCharCode(65 + (c % 26)) + r; c = Math.floor(c / 26) - 1; }
    return r;
  }
  function letterToCol(s) {
    let r = 0;
    for (let i = 0; i < s.length; i++) r = r * 26 + (s.toUpperCase().charCodeAt(i) - 64);
    return r - 1;
  }
  function parseLabel(label) {
    const m = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(label.trim());
    if (!m) return null;
    return { row: parseInt(m[2], 10) - 1, col: letterToCol(m[1]) };
  }
  const label = (row, col) => colToLetter(col) + (row + 1);

  /* ---- packed keys: the same arithmetic as packCellKey / packWorkbookCellKey ---- */
  function isCellCoordinate(row, col) {
    return Number.isInteger(row) && row >= 0 && row < MAX_ROWS && Number.isInteger(col) && col >= 0 && col < MAX_COLS;
  }
  function packCellKey(row, col) {
    if (!isCellCoordinate(row, col)) throw new RangeError('Cell coordinates exceed worksheet limits.');
    return row * MAX_COLS + col;
  }
  function packWorkbookCellKey(ordinal, row, col) {
    if (!Number.isInteger(ordinal) || ordinal < 0 || ordinal >= MAX_SHEET_COUNT) throw new RangeError('Invalid worksheet ordinal.');
    return ordinal * CELL_KEY_SPACE + packCellKey(row, col);
  }
  function unpackWorkbookCellKey(key) {
    if (!Number.isSafeInteger(key) || key < 0) throw new RangeError('Invalid packed workbook cell key.');
    const ordinal = Math.floor(key / CELL_KEY_SPACE), cell = key % CELL_KEY_SPACE;
    return { ordinal, cell, row: Math.floor(cell / MAX_COLS), col: cell % MAX_COLS };
  }

  /* ---- tiny formula language: numbers, refs, + - * /, parens, SUM(range|expr,...) ---- */
  function tokenize(src) {
    const out = []; let i = 0;
    while (i < src.length) {
      const ch = src[i];
      if (/\s/.test(ch)) { i++; continue; }
      let m;
      if ((m = /^\d+(\.\d+)?/.exec(src.slice(i)))) { out.push({ t: 'num', v: m[0] }); i += m[0].length; continue; }
      if ((m = /^\$?[A-Za-z]+\$?\d+/.exec(src.slice(i)))) { out.push({ t: 'ref', v: m[0] }); i += m[0].length; continue; }
      if ((m = /^[A-Za-z]+/.exec(src.slice(i)))) { out.push({ t: 'id', v: m[0].toUpperCase() }); i += m[0].length; continue; }
      if ('+-*/(),:'.includes(ch)) { out.push({ t: ch, v: ch }); i++; continue; }
      throw new Error('Unexpected character "' + ch + '"');
    }
    return out;
  }
  function parse(src) {
    const toks = tokenize(src); let p = 0;
    const peek = () => toks[p], next = () => toks[p++];
    function expr() {
      let left = term();
      while (peek() && (peek().t === '+' || peek().t === '-')) { const op = next().t; left = { type: 'binaryOp', op, left, right: term() }; }
      return left;
    }
    function term() {
      let left = factor();
      while (peek() && (peek().t === '*' || peek().t === '/')) { const op = next().t; left = { type: 'binaryOp', op, left, right: factor() }; }
      return left;
    }
    function factor() {
      const t = next();
      if (!t) throw new Error('Unexpected end of formula');
      if (t.t === '-') return { type: 'unaryOp', op: '-', operand: factor() };
      if (t.t === 'num') return { type: 'number', literal: t.v };
      if (t.t === 'ref') {
        const a = parseLabel(t.v);
        if (peek() && peek().t === ':') {
          next(); const b = next();
          if (!b || b.t !== 'ref') throw new Error('Expected a cell after ":"');
          return { type: 'range', start: a, end: parseLabel(b.v) };
        }
        return { type: 'cellRef', ref: a };
      }
      if (t.t === 'id') {
        if (!next() || toks[p - 1].t !== '(') throw new Error('Only SUM(...) is supported by this model');
        const args = [];
        if (peek() && peek().t !== ')') { args.push(expr()); while (peek() && peek().t === ',') { next(); args.push(expr()); } }
        if (!next() || toks[p - 1].t !== ')') throw new Error('Expected ")"');
        return { type: 'functionCall', name: t.v, args };
      }
      if (t.t === '(') { const e = expr(); if (!next() || toks[p - 1].t !== ')') throw new Error('Expected ")"'); return e; }
      throw new Error('Unexpected "' + t.v + '"');
    }
    const ast = expr();
    if (p !== toks.length) throw new Error('Unexpected "' + toks[p].v + '"');
    return ast;
  }

  /* mirrors collectFormulaDependencies (features/formula-order.ts): dedup'd
   * references, and canEvaluateOwnedAst = false once a range / function appears */
  function collectDependencies(ast) {
    let canEvaluateOwnedAst = true;
    const refs = new Map();
    const add = (a, b = a) => {
      const r = { sheet: null, top: Math.min(a.row, b.row), bottom: Math.max(a.row, b.row), left: Math.min(a.col, b.col), right: Math.max(a.col, b.col) };
      refs.set(JSON.stringify(r), r);
    };
    (function walk(n) {
      switch (n.type) {
        case 'cellRef': add(n.ref); break;
        case 'range': canEvaluateOwnedAst = false; add(n.start, n.end); break;
        case 'functionCall': canEvaluateOwnedAst = false; n.args.forEach(walk); break;
        case 'binaryOp': walk(n.left); walk(n.right); break;
        case 'unaryOp': walk(n.operand); break;
        default: break;
      }
    })(ast);
    return { references: [...refs.values()], names: [], structuredReferences: [], canEvaluateOwnedAst };
  }

  function compile(input) {
    if (typeof input !== 'string' || !input.startsWith('=')) return null;
    try {
      const ast = parse(input.slice(1));
      return Object.assign({ kind: 'compiled', text: input, ast }, collectDependencies(ast));
    } catch (e) { return { kind: 'invalid', text: input, message: e.message }; }
  }

  /* Packed form: a template (shape, shared) + number/text channels (per cell).
   * Mirrors the idea of GraphCapture in internal/packed-graph.ts; channel order
   * is simplified (real nodes also carry spans/anchor flags). */
  function packProgram(program) {
    if (program.kind !== 'compiled') return { shape: 'invalid(message=t0)', numbers: [], texts: [program.message], scalarEligible: false };
    const numbers = [], texts = [];
    let eligible = true;
    const sh = (n) => {
      switch (n.type) {
        case 'number': texts.push(n.literal); return 'number(literal=t' + (texts.length - 1) + ')';
        case 'cellRef': { numbers.push(n.ref.row, n.ref.col); const k = numbers.length - 2; return 'cellRef(row=n' + k + ', col=n' + (k + 1) + ')'; }
        case 'range': { eligible = false; numbers.push(n.start.row, n.start.col, n.end.row, n.end.col); const k = numbers.length - 4; return 'range(n' + k + '..n' + (k + 3) + ')'; }
        case 'unaryOp': return 'unaryOp(op="' + n.op + '", ' + sh(n.operand) + ')';
        case 'binaryOp': return 'binaryOp(op="' + n.op + '", ' + sh(n.left) + ', ' + sh(n.right) + ')';
        case 'functionCall': eligible = false; return 'functionCall(functionId="' + n.name.toLowerCase() + '", [' + n.args.map(sh).join(', ') + '])';
        default: return '?';
      }
    };
    let shape = 'ast=' + sh(program.ast);
    program.references.forEach((r, i) => {
      numbers.push(r.top, r.bottom, r.left, r.right);
      const k = numbers.length - 4; shape += ' references[' + i + ']=(top=n' + k + ', bottom=n' + (k + 1) + ', left=n' + (k + 2) + ', right=n' + (k + 3) + ')';
    });
    shape += ' names=[] structuredReferences=[] canEvaluateOwnedAst=' + (program.canEvaluateOwnedAst ? 'true' : 'false');
    return { shape, numbers, texts, scalarEligible: eligible };
  }
  /* Layout cache key of FormulaProgramCompiler (token layout): only scalar-
   * eligible shapes are cached; the key keeps structure, drops literal/coords. */
  function layoutKey(program) {
    if (program.kind !== 'compiled') return null;
    const packed = packProgram(program);
    return packed.scalarEligible ? program.text.replace(/\$?[A-Za-z]+\$?\d+/g, 'R').replace(/\d+(\.\d+)?/g, 'N') : null;
  }

  /* ---- illustrative evaluation of an AST against a context ---- */
  function arith(op, a, b) {
    if (typeof a === 'string' && a[0] === '#') return a;
    if (typeof b === 'string' && b[0] === '#') return b;
    const x = a === null || a === '' ? 0 : Number(a), y = b === null || b === '' ? 0 : Number(b);
    if (Number.isNaN(x) || Number.isNaN(y)) return '#VALUE!';
    if (op === '+') return x + y;
    if (op === '-') return x - y;
    if (op === '*') return x * y;
    return y === 0 ? '#DIV/0!' : x / y;
  }
  function evalAst(n, ctx) {
    switch (n.type) {
      case 'number': return Number(n.literal);
      case 'cellRef': return ctx.cell(n.ref.row, n.ref.col);
      case 'unaryOp': { const v = evalAst(n.operand, ctx); return typeof v === 'string' && v[0] === '#' ? v : -Number(v || 0); }
      case 'binaryOp': {
        const l = evalAst(n.left, ctx);
        if (typeof l === 'string' && l[0] === '#') return l;
        const r = evalAst(n.right, ctx);
        return arith(n.op, l, r);
      }
      case 'range': return ctx.range(n.start.row, n.start.col, n.end.row, n.end.col);
      case 'functionCall': {
        if (n.name !== 'SUM') return '#NAME?';
        let sum = 0;
        for (const a of n.args) {
          const v = evalAst(a, ctx);
          const list = Array.isArray(v) ? v : [v];
          for (const x of list) {
            if (typeof x === 'string' && x[0] === '#') return x;
            if (typeof x === 'number') sum += x;
          }
        }
        return sum;
      }
      default: return '#VALUE!';
    }
  }

  /* ---- the simulated pipeline ---- */
  const SHEET = 'SHEET1';
  const cmpEntry = (a, b) => a.top - b.top || a.left - b.left || a.bottom - b.bottom || a.right - b.right
    || a.ownerRow - b.ownerRow || a.ownerCol - b.ownerCol || (a.kind < b.kind ? -1 : a.kind > b.kind ? 1 : 0);
  const sameRead = (a, b) => a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right && a.kind === b.kind;
  const emptyCounters = () => ({
    parses: 0, selReads: 0, selQueries: 0, orderArrays: 0, orderObjects: 0, orderViews: 0,
    astMaterialized: 0, scalarEvals: 0, recordExpansions: 0, depRangeObjects: 0, depChannelSlots: 0,
    tracesReused: 0, tracesSealed: 0, indexEdits: 0, indexBulkEntries: 0,
  });

  /* Build a committed baseline by a silent "open". state = {inputs, programs, values, traces, index} */
  function simulate(opts) {
    const mode = opts.mode === 'optimized' ? 'optimized' : 'normal';
    const scenario = opts.scenario; // 'open' | 'edit' | 'full'
    const events = [];
    const counters = emptyCounters();
    const silent = !!opts.silent;

    let base = opts.baseline || null;           // committed previous version (for edit/full)
    let inputs = Object.assign({}, opts.inputs); // inputs AFTER the command
    const changes = [];
    if (scenario === 'edit') {
      changes.push(opts.edit.cell);
      inputs[opts.edit.cell] = opts.edit.text;
    }
    const keyOf = (r, c) => r + ',' + c;
    const locOf = (lab) => parseLabel(lab);
    const prevPrograms = base ? base.programs : {};
    const programs = Object.assign({}, prevPrograms); // label -> program
    const prevValues = base ? base.values : {};
    const prevTraces = base ? base.traces : {};
    const prevIndex = base ? base.index.slice() : [];
    const values = {};                           // working calculated values (label -> value)
    const reads = {};                            // label -> observed reads (this run)
    const states = {};
    const dirty = new Set();
    let order = [], path = [];
    let index = null;
    const cycleKeys = new Set();
    let phase = 0;
    const seenLayouts = new Set();

    const cellsInGrid = Object.keys(inputs);
    function literalOf(lab) {
      const t = inputs[lab];
      if (t === undefined || t === '') return null;
      if (t.startsWith('=')) return null;
      const n = Number(t);
      return Number.isNaN(n) ? t : n;
    }
    // working values start from the previous version's results (edit/full) or the literal seed (open)
    for (const lab of cellsInGrid) {
      if (!inputs[lab]) continue;
      if (!inputs[lab].startsWith('=')) values[lab] = literalOf(lab);
      else if (scenario !== 'open' && prevValues[lab] !== undefined && prevPrograms[lab]) values[lab] = prevValues[lab];
    }

    function snap(note, extra) {
      if (silent) return;
      events.push(Object.assign({
        phase, note,
        dirty: [...dirty], order: order.map((o) => o), path: path.slice(),
        values: Object.assign({}, values), states: Object.assign({}, states),
        reads: JSON.parse(JSON.stringify(reads)),
        index: index ? index.map((e) => Object.assign({}, e)) : null,
        counters: Object.assign({}, counters),
      }, extra || {}));
    }

    /* 1. compile (planCompiledSheet) */
    phase = 1;
    const toCompile = scenario === 'open' ? cellsInGrid.filter((l) => inputs[l] && inputs[l].startsWith('='))
      : scenario === 'edit' ? changes : [];
    if (scenario === 'full') snap('Compile: nothing to do. workbook.recalculate passes changes = {}, so planCalculation compiles no cell and keeps previousPrograms.');
    for (const lab of toCompile) {
      const had = !!prevPrograms[lab];
      const prog = compile(inputs[lab]);
      if (prog) {
        programs[lab] = prog;
        if (mode === 'normal') counters.parses++;
        else {
          const key = layoutKey(prog);
          if (key && seenLayouts.has(key)) { /* bound from cached layout, no parse */ } else { counters.parses++; if (key) seenLayouts.add(key); }
        }
        snap('Compile ' + lab + ' (' + inputs[lab] + ') into a stored program' + (prog.kind === 'invalid' ? ' (invalid: ' + prog.message + ')' : '') + '.', { focus: lab });
      } else {
        delete programs[lab];
        snap('Compile ' + lab + ': the new content is not a formula, so its program' + (had ? ' (previous one) is removed' : ' stays absent') + '.', { focus: lab });
      }
    }

    /* 2. select dirty (createDirtyFormulaSelection) */
    phase = 2;
    const hasProgram = (lab) => !!programs[lab];
    const intersecting = (lab, includeInputs) => {
      const p = locOf(lab);
      counters.selQueries++;
      return prevIndex.filter((e) => e.top <= p.row && e.bottom >= p.row && e.left <= p.col && e.right >= p.col
        && (includeInputs || e.kind !== 'inputs')).map((e) => e.owner);
    };
    const pending = [];
    function include(lab, why, from) {
      if (dirty.has(lab)) return;
      dirty.add(lab);
      counters.selReads++; // include() reads the previous calculated cell for spill extent
      pending.push(lab);
      snap('include(' + lab + '): ' + why, { focus: lab, from: from });
    }
    function drain() {
      while (pending.length) {
        const lab = pending.pop();
        const owners = intersecting(lab, false);
        snap('Reverse-index query for the rectangle of ' + lab + ' finds readers: ' + (owners.length ? owners.join(', ') : 'none') + '.', { focus: lab });
        for (const o of owners) include(o, 'it read ' + lab + ' last time.', lab);
      }
    }
    if (scenario === 'open') {
      for (const lab of toCompile) include(lab, 'a freshly compiled formula (the reverse index is empty, so queries find nothing).');
      drain();
      for (const lab of Object.keys(programs)) { if (!dirty.has(lab)) dirty.add(lab); }
      snap('input.full is true for an open (incremental = false): every program key is added to the dirty set.');
    } else if (scenario === 'edit') {
      const lab = changes[0];
      if (programs[lab] || prevPrograms[lab]) include(lab, 'its formula changed or was removed (lifecycle work).');
      const owners = intersecting(lab, true);
      snap('invalidate(' + lab + ', authored = true): index query (values + inputs reads) finds ' + (owners.length ? owners.join(', ') : 'no readers') + '.', { focus: lab });
      for (const o of owners) include(o, 'it read ' + lab + ' last time.', lab);
      drain();
    } else {
      const all = Object.keys(programs);
      if (mode === 'normal') {
        // behaviour before b3ddb581: include() per program
        for (const lab of all) include(lab, 'full scan using include(): one old-cell read plus one index query each.');
        drain();
      } else {
        for (const lab of all) dirty.add(lab);
        snap('Bulk selection (b3ddb581): every program key goes straight into the dirty set. No old-cell reads, no index queries.');
      }
    }
    // the clean projection removes old results of dirty formulas
    for (const lab of dirty) if (inputs[lab] && inputs[lab].startsWith('=')) delete values[lab];
    snap('cleanProjection: old results of the ' + dirty.size + ' dirty formula cell(s) are deleted from the working projection.');

    /* 3. order (planFormulaOrder) */
    phase = 3;
    const locs = [...dirty].filter(hasProgram).sort((a, b) => { const p = locOf(a), q = locOf(b); return p.row - q.row || p.col - q.col; });
    const direct = new Map(locs.map((l, i) => [l, i]));           // numeric ids local to this plan
    const stateArr = new Uint8Array(locs.length);                  // 0 unseen, 1 active, 2 done
    const refsOf = (lab) => (programs[lab] && programs[lab].kind === 'compiled') ? programs[lab].references : [];
    const cursorOk = mode === 'optimized' && (scenario === 'open' || scenario === 'full');
    function depsOf(lab) {
      const refs = refsOf(lab);
      if (cursorOk) counters.orderViews++; else { counters.orderArrays++; counters.orderObjects += refs.length; }
      const res = [];
      for (const r of refs) {
        for (const other of locs) {
          const q = locOf(other);
          if (q.row >= r.top && q.row <= r.bottom && q.col >= r.left && q.col <= r.right) { const id = direct.get(other); if (!res.includes(id)) res.push(id); }
        }
      }
      return res;
    }
    const outOrder = [];
    snap('Order: ' + locs.length + ' dirty formula(s) get local numeric ids 0..' + (locs.length - 1) + '; dependencies are looked up through ' + (cursorOk ? 'the packed reference cursor (readStoredDirectReferencesAt).' : 'expanded FormulaReference arrays (readStoredProgramReferences).'));
    for (let id = 0; id < locs.length; id++) {
      if (stateArr[id] === 2) continue;
      const stack = [{ id, deps: depsOf(locs[id]), next: 0 }]; stateArr[id] = 1;
      while (stack.length) {
        const f = stack[stack.length - 1];
        if (f.next < f.deps.length) {
          const d = f.deps[f.next++];
          if (stateArr[d] === 0) { stateArr[d] = 1; stack.push({ id: d, deps: depsOf(locs[d]), next: 0 }); }
        } else {
          stack.pop(); stateArr[f.id] = 2; outOrder.push(locs[f.id]);
          order = outOrder.slice();
          snap(locs[f.id] + ' is finished after its dependencies: appended to the order (post-order depth-first).', { focus: locs[f.id] });
        }
      }
    }
    order = outOrder.slice();

    /* 4. evaluate with observed reads (calculate / read in features/calculation.ts) */
    phase = 4;
    const passDirty = new Set(dirty);
    function currentValue(lab) { return values[lab] === undefined ? null : values[lab]; }
    function recordRead(owner, top, left, bottom, right) {
      const list = reads[owner] || (reads[owner] = []);
      const r = { sheet: SHEET, top, left, bottom, right, kind: 'values' };
      if (!list.some((x) => sameRead(x, r))) list.push(r);
    }
    function calculate(lab) {
      if (!passDirty.has(lab)) return currentValue(lab);
      if (states[lab] === 'done') return currentValue(lab);
      if (states[lab] === 'evaluating') {
        const at = path.indexOf(lab);
        for (const m of path.slice(at)) cycleKeys.add(m);
        snap('Cycle: ' + lab + ' is already evaluating. Members of the path are flagged (the real code uses strongly connected components over several passes).', { focus: lab });
        return currentValue(lab);
      }
      if (!hasProgram(lab)) return currentValue(lab);
      states[lab] = 'evaluating'; path.push(lab); reads[lab] = [];
      const prog = programs[lab];
      const how = prog.kind === 'invalid' ? 'invalid program: result is #NAME?'
        : mode === 'optimized' && packProgram(prog).scalarEligible ? 'scalar template executed straight from channels (evaluateStoredScalarProgram)'
          : mode === 'optimized' ? 'not scalar-eligible: program materialized then evaluate(ast)' : 'program materialized to an object AST then evaluate(ast)';
      snap('calculate(' + lab + '): ' + how + '.', { focus: lab });
      if (mode === 'optimized' && prog.kind === 'compiled' && packProgram(prog).scalarEligible) counters.scalarEvals++; else if (prog.kind === 'compiled') counters.astMaterialized++;
      const p = locOf(lab);
      const ctx = {
        cell(row, col) {
          const target = label(row, col);
          recordRead(lab, row, col, row, col);
          let v;
          if (hasProgram(target)) { snap(lab + ' reads ' + target + ', which has a program: calculate(' + target + ') first.', { focus: target }); v = calculate(target); if (cycleKeys.has(lab) && cycleKeys.has(target)) v = null; }
          else v = currentValue(target) === null ? literalOf(target) : currentValue(target);
          snap(lab + ' read ' + target + ' = ' + (v === null ? '(blank)' : v) + '; recorded as range ' + target + ':' + target + '.', { focus: lab, reader: lab, readRect: { top: row, left: col, bottom: row, right: col } });
          return v;
        },
        range(r1, c1, r2, c2) {
          const top = Math.min(r1, r2), bottom = Math.max(r1, r2), left = Math.min(c1, c2), right = Math.max(c1, c2);
          recordRead(lab, top, left, bottom, right); // ONE range read, then cells with record = false
          const out = [];
          for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) {
            const target = label(r, c);
            if (hasProgram(target)) { snap(lab + ' reads ' + target + ' inside its range: calculate(' + target + ') first.', { focus: target }); out.push(calculate(target)); }
            else out.push(currentValue(target) === null ? literalOf(target) : currentValue(target));
          }
          snap(lab + ' read range ' + label(top, left) + ':' + label(bottom, right) + ' as ONE recorded range.', { focus: lab, reader: lab, readRect: { top, left, bottom, right } });
          return out;
        },
      };
      let result;
      if (prog.kind === 'invalid') result = '#NAME?';
      else { try { result = evalAst(prog.ast, ctx); } catch (e) { result = '#VALUE!'; } }
      if (Array.isArray(result)) result = result[0] === undefined ? null : result[0];
      if (cycleKeys.has(lab)) result = '#CYCLE!';
      // project(): scalar compare with the previous record
      const had = Object.prototype.hasOwnProperty.call(prevValues, lab) && prevPrograms[lab];
      if (had && mode === 'normal') counters.recordExpansions++;
      const unchanged = had && Object.is(prevValues[lab], result);
      values[lab] = result;
      path.pop(); states[lab] = 'done';
      snap(lab + ' = ' + result + (unchanged ? ' (equal to the previous result: the provisional edit is reverted, storage identity is kept).' : '.'), { focus: lab, changed: !unchanged });
      return result;
    }
    for (const lab of order) calculate(lab);
    path = [];
    snap('Every ordered formula is done. The real loop now checks whether cycles/spills settled; this model needs one pass.');

    /* 5. reconcile dependency traces + reverse index (planPrepareCalculationMetadata) */
    phase = 5;
    const traces = Object.assign({}, prevTraces);
    let work = prevIndex.slice();
    const bulk = prevIndex.length === 0 && Object.keys(prevTraces).length === 0;
    index = work.slice().sort(cmpEntry);
    if (bulk) { work = []; index = []; }
    for (const lab of [...dirty]) {
      const p = locOf(lab);
      if (!hasProgram(lab)) {
        const old = prevTraces[lab] || [];
        delete traces[lab];
        work = work.filter((e) => e.owner !== lab);
        index = work.slice().sort(cmpEntry);
        counters.indexEdits += old.length;
        snap(lab + ' no longer owns a program: its trace is deleted and its reverse-index entries are removed.', { focus: lab });
        continue;
      }
      const nowReads = reads[lab] || [];
      const old = prevTraces[lab];
      const same = old && old.length === nowReads.length && old.every((r, i) => sameRead(r, nowReads[i]));
      if (mode === 'normal') { counters.depRangeObjects += nowReads.length + (old ? old.length : 0); }
      if (same) {
        counters.tracesReused++;
        snap(lab + ': observed reads equal the previous trace, so the old trace token is reused (no index change).', { focus: lab, reconcile: 'kept' });
        continue;
      }
      counters.tracesSealed++;
      if (mode === 'optimized') counters.depChannelSlots += nowReads.length;
      traces[lab] = nowReads.map((r) => Object.assign({}, r));
      if (bulk) {
        counters.indexBulkEntries += nowReads.length;
        for (const r of nowReads) work.push(Object.assign({ owner: lab, ownerRow: p.row, ownerCol: p.col }, r));
        snap(lab + ': new trace sealed (' + nowReads.length + ' read(s)); InitialReadIndexBuilder.addTrace collects its locators for one bulk sort.', { focus: lab, reconcile: 'sealed' });
      } else {
        const removed = (old || []).filter((o) => !nowReads.some((r) => sameRead(o, r)));
        const added = nowReads.filter((r) => !(old || []).some((o) => sameRead(o, r)));
        work = work.filter((e) => !(e.owner === lab && removed.some((o) => sameRead(o, e))));
        for (const r of added) work.push(Object.assign({ owner: lab, ownerRow: p.row, ownerCol: p.col }, r));
        counters.indexEdits += removed.length + added.length;
        index = work.slice().sort(cmpEntry);
        snap(lab + ': trace changed. ReadIndexEditor.updateTrace removes ' + removed.length + ' and inserts ' + added.length + ' entr' + (removed.length + added.length === 1 ? 'y' : 'ies') + '.', { focus: lab, reconcile: 'sealed' });
      }
    }
    index = work.slice().sort(cmpEntry);
    if (bulk) snap('InitialReadIndexBuilder.planFinish: all ' + index.length + ' locators are sorted once, de-duplicated and sealed into leaf pages (up to 256 each) and branches (up to 64 children).');

    /* 6. publish */
    phase = 6;
    const finalValues = {};
    for (const lab of Object.keys(inputs)) {
      if (!inputs[lab]) continue;
      finalValues[lab] = programs[lab] ? values[lab] : literalOf(lab);
    }
    for (const lab of Object.keys(programs)) if (!inputs[lab] || !inputs[lab].startsWith('=')) delete programs[lab];
    snap('planCalculation returns { cells, programs, dependencies, readIndex, ... }. planCalculatedState wraps them into a candidate WorkbookState; the command coordinator then prepares and publishes it as one pointer swap.');
    return {
      events, counters, mode, scenario,
      state: { inputs, programs, values: finalValues, traces, index },
    };
  }

  function openBaseline(inputs) {
    return simulate({ scenario: 'open', mode: 'optimized', inputs, silent: true }).state;
  }

  g.Sim = {
    MAX_ROWS, MAX_COLS, MAX_SHEET_COUNT, CELL_KEY_SPACE,
    colToLetter, letterToCol, parseLabel, label,
    packCellKey, packWorkbookCellKey, unpackWorkbookCellKey,
    parse, compile, packProgram, collectDependencies, simulate, openBaseline,
  };
})(typeof window !== 'undefined' ? window : globalThis);
