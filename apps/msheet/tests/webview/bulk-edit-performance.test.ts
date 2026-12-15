import {readActiveLibraryBytes} from "./workbook-library-storage";
import { afterAll, beforeAll, expect, test } from "bun:test";
import { resolve } from "node:path";
import { RuntimeMsheetFormatAdapter } from "@msheet/msheet-format/runtime";
import {cellAddress, interactionTarget, observeSelectionOnFrame} from "./selection-frame-probe";

const VLRP_ROW_COUNT = 9_989;
const VLRP_FIELD_COUNT = 13;
const PASTE_BUDGET_MS = 1_000;
const CLEAR_BUDGET_MS = 500;
const UNDO_BUDGET_MS = 500;
const MAIN_THREAD_GAP_BUDGET_MS = 200;
const INTERACTION_LATENCY_BUDGET_MS = 200;
const INTERACTION_HANDLER_BUDGET_MS = 16;
const SELECTION_OBSERVED_ON_FRAME_BUDGET_MS = 100;
const dist = resolve(import.meta.dir, "../../dist");
const grid = '[data-testid="workbook-grid"]';
const nameBox = '[data-testid="active-cell-label"]';
const formula = 'textarea[aria-label="Formula bar"]';
const saved = `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`;
let server: ReturnType<typeof Bun.serve>, origin: string;

beforeAll(async () => {
  if (!await Bun.file(resolve(dist, "index.html")).exists()) throw Error("Build @msheet/app before this benchmark.");
  server = Bun.serve({ hostname: "127.0.0.1", port: 0, async fetch(request) {
    const path = new URL(request.url).pathname;
    if (path !== "/" && !/^\/assets\/[^/]+$/.test(path)) return new Response("Not found", { status: 404 });
    return new Response(Bun.file(resolve(dist, path === "/" ? "index.html" : path.slice(1))));
  } });
  origin = `http://127.0.0.1:${server.port}`;
});
afterAll(() => server?.stop(true));

async function wait(view: Bun.WebView, expression: string) {
  const deadline = Date.now() + 20_000;
  while (Date.now() < deadline) {
    const state = JSON.parse(String(await view.evaluate(`JSON.stringify({done: !!(${expression}), error: document.querySelector('[role="alert"]')?.textContent, textLength: window.__bulk?.textLength})`)));
    if (state.error) throw Error(`Bulk-edit command rejected${state.textLength ? ` (${state.textLength} clipboard characters)` : ""}: ${state.error}`);
    if (state.done) return;
    await Bun.sleep(25);
  }
  throw Error(`Timed out: ${expression}; page: ${await view.evaluate("document.body.innerText")}`);
}

async function select(view: Bun.WebView, address: string) {
  await view.evaluate(`(() => {
    const input = document.querySelector('${nameBox}'); input.focus();
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(address)});
    input.dispatchEvent(new Event('input', {bubbles: true}));
  })()`);
  await view.evaluate(`document.querySelector('${nameBox}').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  await wait(view, `document.activeElement !== document.querySelector('${nameBox}')`);
}

async function storedCells(view: Bun.WebView) {
  await wait(view, saved);
  const raw = await view.evaluate(readActiveLibraryBytes) as number[];
  const document = (await new RuntimeMsheetFormatAdapter({}).import(new Uint8Array(raw))).document;
  return document.sheets[document.sheetOrder[0]!]!.cells;
}

interface InteractionSample {
  kind: "keyboard" | "pointer";
  pendingAtDispatch: boolean;
  selectionMatched: boolean;
  expectedNameBox: string;
  observedNameBox: string;
  handled: boolean;
  handlerMs: number;
  selectionObservedOnFrameMs: number;
  latencyMs: number;
}
async function probe(view: Bun.WebView, kind: InteractionSample["kind"], index: number): Promise<InteractionSample> {
  const start = performance.now();
  const sample = JSON.parse(String(await view.evaluate(`(async () => {
    const root = document.querySelector('${grid}'); root.focus();
    const before = document.querySelector('${nameBox}').value;
    const expectedSelection = window.__selectionFrameProbe.interactionTarget(before, ${JSON.stringify(kind)}, ${index});
    const pendingAtDispatch = window.__bulk.pending, started = performance.now();
    let event;
    if (${JSON.stringify(kind)} === 'keyboard') {
      event = new KeyboardEvent('keydown', {key: 'ArrowDown', bubbles: true, cancelable: true}); root.dispatchEvent(event);
    } else {
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]'), rect = canvas.getBoundingClientRect();
      const target = ${index % 4 === 1 ? 2 : 4};
      const options = {bubbles: true, cancelable: true, pointerId: 17, pointerType: 'mouse', isPrimary: true, button: 0,
        clientX: rect.left + 50 + target * 100 + 50, clientY: rect.top + 24 + target * 24 + 12};
      event = new PointerEvent('pointerdown', {...options, buttons: 1}); canvas.dispatchEvent(event);
      root.dispatchEvent(new PointerEvent('pointerup', {...options, buttons: 0}));
    }
    const handlerMs = performance.now() - started;
    // Keep the original dispatch-to-animation-frame observation interval.
    // Require the intended cell address; this callback does not prove paint.
    const observation = await window.__selectionFrameProbe.observeSelectionOnFrame({beforeNameBox: before,
      expectedSelection, dispatchAt: started, now: () => performance.now(),
      readNameBox: () => document.querySelector('${nameBox}').value,
      requestFrame: callback => requestAnimationFrame(callback)});
    return JSON.stringify({kind: ${JSON.stringify(kind)}, pendingAtDispatch, handled: event.defaultPrevented,
      ...observation, handlerMs});
  })()`)));
  return { ...sample, latencyMs: performance.now() - start };
}

async function measureEdit(view: Bun.WebView, dispatch: string, expected: string) {
  return Number(await view.evaluate(`new Promise((resolve, reject) => {
    const started = performance.now();
    const cleanup = () => {observer.disconnect(); clearInterval(poll); clearTimeout(timeout);};
    const check = () => {
      const error = document.querySelector('[role="alert"]')?.textContent;
      if (error) {cleanup(); reject(Error(error));}
      else if (document.querySelector('${formula}')?.value === ${JSON.stringify(expected)}) {cleanup(); resolve(performance.now() - started);}
    };
    const observer = new MutationObserver(check); observer.observe(document.body, {subtree: true, childList: true, attributes: true, characterData: true});
    const poll = setInterval(check, 8), timeout = setTimeout(() => {cleanup(); reject(Error('Edit did not finish'));}, 20000);
    ${dispatch}; check();
  })`));
}

// These are the original single-paste workload and user-visible timing gates.
// Private legacy worker phases and dictionary compression are intentionally not
// asserted: this benchmark exercises the shipped app without runtime imports.
test("benchmarks compiled VLRP-scale paste, clear, undo, and redo", async () => {
  await using view = new Bun.WebView({ width: 1_000, height: 700, dataStore: "ephemeral" });
  try {
    await view.navigate(origin);
    await wait(view, `!!document.querySelector('${grid}')`);
    await view.evaluate(`(() => {
      const cellAddress = ${cellAddress.toString()};
      window.__selectionFrameProbe = {interactionTarget: ${interactionTarget.toString()},
        observeSelectionOnFrame: ${observeSelectionOnFrame.toString()}};
    })()`);
    await view.evaluate(`(() => {
      const rows = Array.from({length: ${VLRP_ROW_COUNT}}, (_, row) => Array.from({length: ${VLRP_FIELD_COUNT}}, (_, col) => {
        if (row === 0) return 'Field ' + col;
        if (col === 0) return 'Act-' + row;
        if (col === 1) return ['MA', 'FR', 'EU'][row % 3];
        if (col === 2) return ['Order', 'Decree', 'Law', 'Circular'][row % 4];
        if (col === 12) return 'Legal act description ' + (row % 2500) + ' ' + 'regulatory provision and publication metadata '.repeat(18);
        return (row + col) % 4 === 0 ? '' : 'Category-' + col + '-' + (row % 20);
      }));
      const text = rows.map(row => row.map(value => '"' + value.replaceAll('"', '""') + '"').join('\\t')).join('\\n');
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', text);
      const root = document.querySelector('${grid}'); root.focus();
      const benchmark = window.__bulk = {pending: true, textLength: text.length, pasteResponsivenessSamples: 0, maxPasteMainThreadGapMs: 0};
      let last = performance.now(); const started = last;
      const sample = () => {
        const now = performance.now();
        if (now - last > benchmark.maxPasteMainThreadGapMs) {
          benchmark.maxPasteMainThreadGapMs = now - last;
          benchmark.gapFromMs = last - started; benchmark.gapToMs = now - started;
        }
        last = now; benchmark.pasteResponsivenessSamples++;
      };
      const cleanup = () => {clearInterval(sampler); clearTimeout(timeout); observer.disconnect();};
      const check = () => {
        const error = document.querySelector('[role="alert"]')?.textContent;
        if (error || document.querySelector('[aria-label="Undo"]')?.disabled === false) {
          sample(); benchmark.pasteMs = performance.now() - started; benchmark.error = error; benchmark.pending = false; cleanup();
        }
      };
      const observer = new MutationObserver(check); observer.observe(document.body, {subtree: true, childList: true, attributes: true, characterData: true});
      const sampler = setInterval(() => {sample(); check();}, 8);
      const timeout = setTimeout(() => {benchmark.error = 'Paste did not finish'; benchmark.pending = false; cleanup();}, 20000);
      root.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
      check();
    })()`);
    const interactions: InteractionSample[] = [];
    for (let index = 0; index < 200; index++) {
      const sample = await probe(view, index % 2 === 0 ? "keyboard" : "pointer", index);
      interactions.push(sample);
      if (!sample.pendingAtDispatch) break;
      await Bun.sleep(2);
    }
    await wait(view, "!window.__bulk.pending");
    const paste = JSON.parse(String(await view.evaluate("JSON.stringify(window.__bulk)")));
    if (paste.error) throw Error(`Single paste (${paste.textLength} characters) failed: ${paste.error}`);
    expect(paste.textLength).toBe(9_936_616);
    const baseline: InteractionSample[] = [];
    for (let index = 0; index < 10; index++) baseline.push(await probe(view, index % 2 === 0 ? "keyboard" : "pointer", index));
    console.log("Compiled bulk paste and baseline probes", {paste, baseline});
    const afterPaste = await storedCells(view);
    expect(afterPaste.length).toBeGreaterThan(90_000);
    // Verify every field, including blanks, before evaluating speed.
    const actual = new Map(afterPaste.map(cell => [`${cell.row}:${cell.col}`, cell.data.content?.input ?? ""]));
    for (let row = 0; row < VLRP_ROW_COUNT; row++) for (let col = 0; col < VLRP_FIELD_COUNT; col++) {
      const expected = row === 0 ? `Field ${col}` : col === 0 ? `Act-${row}` : col === 1 ? ["MA", "FR", "EU"][row % 3]
        : col === 2 ? ["Order", "Decree", "Law", "Circular"][row % 4]
        : col === 12 ? `Legal act description ${row % 2500} ` + "regulatory provision and publication metadata ".repeat(18)
        : (row + col) % 4 === 0 ? "" : `Category-${col}-${row % 20}`;
      expect(actual.get(`${row}:${col}`) ?? "").toBe(expected);
    }
    await select(view, `A1:M${VLRP_ROW_COUNT}`);
    await wait(view, `document.querySelector('${formula}')?.value === 'Field 0'`);
    const clearMs = await measureEdit(view, `document.querySelector('${grid}').dispatchEvent(new KeyboardEvent('keydown', {key: 'Delete', bubbles: true, cancelable: true}))`, "");
    const afterClear = await storedCells(view);
    expect(afterClear.length).toBe(0);
    const undoClearMs = await measureEdit(view, `document.querySelector('[aria-label="Undo"]').click()`, "Field 0");
    expect(await storedCells(view)).toEqual(afterPaste);
    const redoClearMs = await measureEdit(view, `document.querySelector('[aria-label="Redo"]').click()`, "");
    expect(await storedCells(view)).toEqual(afterClear);
    expect(await view.evaluate(`performance.getEntriesByType('resource').some(entry => entry.name.includes('/src/'))`)).toBe(false);
    const active = interactions.filter(sample => sample.pendingAtDispatch);
    const baselineLatencies = baseline.map(sample => sample.latencyMs).sort((a, b) => a - b);
    const result = { ...paste, clearMs, undoClearMs, redoClearMs, storedCellsAfterPaste: afterPaste.length, storedCellsAfterClear: afterClear.length,
      baselineInteractionP95Ms: baselineLatencies[Math.ceil(baselineLatencies.length * 0.95) - 1], interactionProbeCount: active.length,
      keyboardSelectionsObserved: active.filter(sample => sample.kind === "keyboard" && sample.selectionMatched).length,
      pointerSelectionsObserved: active.filter(sample => sample.kind === "pointer" && sample.handled && sample.selectionMatched).length,
      maxInteractionLatencyMs: Math.max(0, ...active.map(sample => sample.latencyMs)),
      maxInteractionHandlerMs: Math.max(0, ...active.map(sample => sample.handlerMs)),
      maxSelectionObservedOnFrameMs: Math.max(0, ...active.map(sample => sample.selectionObservedOnFrameMs)) };
    console.log("Compiled VLRP-scale bulk edit benchmark (expected selection observed on frame)", result);
    expect(baseline.some(sample => sample.kind === "keyboard" && sample.selectionMatched)).toBe(true);
    expect(baseline.some(sample => sample.kind === "pointer" && sample.handled && sample.selectionMatched)).toBe(true);
    expect(result.pasteMs).toBeLessThan(PASTE_BUDGET_MS);
    expect(result.pasteResponsivenessSamples).toBeGreaterThan(2);
    expect(result.maxPasteMainThreadGapMs).toBeLessThan(MAIN_THREAD_GAP_BUDGET_MS);
    expect(result.interactionProbeCount).toBeGreaterThan(2);
    expect(result.keyboardSelectionsObserved).toBeGreaterThan(0);
    expect(result.pointerSelectionsObserved).toBeGreaterThan(0);
    expect(active.every(sample => sample.selectionMatched && sample.observedNameBox === sample.expectedNameBox)).toBe(true);
    expect(result.maxInteractionLatencyMs).toBeLessThan(INTERACTION_LATENCY_BUDGET_MS);
    expect(result.maxInteractionHandlerMs).toBeLessThan(INTERACTION_HANDLER_BUDGET_MS);
    expect(result.maxSelectionObservedOnFrameMs).toBeLessThan(SELECTION_OBSERVED_ON_FRAME_BUDGET_MS);
    expect(result.clearMs).toBeLessThan(CLEAR_BUDGET_MS);
    expect(result.undoClearMs).toBeLessThan(UNDO_BUDGET_MS);
    expect(result.redoClearMs).toBeLessThan(CLEAR_BUDGET_MS);
  } catch (error) {
    await Bun.write(resolve(import.meta.dir, '../../../../.tmp/bulk-edit-performance-failure.png'), await view.screenshot({ format: 'png' }));
    throw error;
  }
  // Allow correctness and persistence diagnostics to finish even when an
  // operation exceeds its unchanged performance limit above.
}, 120_000);
