import {expect, test} from "bun:test";
import {mkdtemp, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join, resolve} from "node:path";
import {writeXlsx, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {importedInsertionBrowser} from "./imported-insertion-browser";

const sheet = (name: string, zoom: string, cells: XlsxCoreWorksheetRecord["cells"]): XlsxCoreWorksheetRecord => ({
  name, visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
  zoomScale: zoom, zoomScaleNormal: zoom, merges: [], columns: [], rows: [], cells,
});
const xlsx = (sheets: XlsxCoreWorksheetRecord[]) => writeXlsx({dateSystem: "1900", calculationMode: "automatic",
  fullCalculationOnLoad: true, styles: [{}], sheets});
const reset = '[data-testid="status-bar"] button[aria-label="Reset zoom to 100%"]';
const zoomIn = '[data-testid="status-bar"] button[aria-label="Zoom in"]';

test("imports per-sheet zoom, switches tabs, saves zoom across reload and undo, and continues editing", async () => {
  const server = await startCompiledWorkbookServer(), directory = await mkdtemp(join(tmpdir(), "msheet-zoom-"));
  try {
    const path = join(directory, "sheet-zoom.xlsx");
    await Bun.write(path, await xlsx([sheet("Zoom 80", "80", [{row: 0, col: 0, value: {kind: "number", value: 1}}]), sheet("Zoom 100", "100", [])]));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin);
    await ui.open(path);
    const percent = (value: string) => ui.wait(`document.querySelector('${reset}')?.textContent.trim()`, value);
    const tab = async (index: number) => {
      await view.click(`[data-testid="workbook-sheet-tabs"] [role="tab"][data-sheet-id="sheet-${index + 1}"]`);
    };
    await percent("80%");
    expect(await view.evaluate(`document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]').length`)).toBe(2);
    await tab(1); await percent("100%");
    await tab(0); await percent("80%");
    await ui.edit("A1", "2");
    await view.click(zoomIn); await percent("90%"); await ui.saved();
    const saved = await ui.document();
    expect(saved.sheetOrder).toHaveLength(2);
    expect(saved.sheets[saved.sheetOrder[0]].zoom).toBe(90);
    expect(saved.sheets[saved.sheetOrder[1]].zoom).toBeUndefined();
    await ui.history(); await percent("90%"); await ui.goTo("A1"); await ui.value("1");
    await view.reload(); await ui.saved(); await percent("90%");
    await tab(1); await percent("100%"); await tab(0); await percent("90%");
    await ui.goTo("A1"); await ui.value("1");
    await ui.edit("A1", "42");
    const edited = await ui.document();
    expect(edited.sheets[edited.sheetOrder[0]].zoom).toBe(90);
    expect(edited.sheets[edited.sheetOrder[0]].cells).toHaveLength(1);
    expect(edited.sheets[edited.sheetOrder[0]].cells[0].data.content).toEqual({kind: "literal", input: "42", value: {kind: "number", value: 42}, source: {kind: "number", isPercent: false, fractionDigits: 0}});
    await Bun.write(resolve(import.meta.dir, "../../../../.tmp/sheet-zoom.png"), await view.screenshot({format: "png"}));
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 60000);

test("keeps the leading visible row near row 2000 through 50 and 100 percent without native scroll clamping", async () => {
  const server = await startCompiledWorkbookServer(), directory = await mkdtemp(join(tmpdir(), "msheet-zoom-anchor-"));
  try {
    const path = join(directory, "deep-zoom.xlsx");
    // At 50%, this sheet's entire height is smaller than the old deep offset.
    await Bun.write(path, await xlsx([sheet("Deep", "100", Array.from({length: 3000}, (_, row) => ({
      row, col: 0, value: {kind: "string" as const, value: `Row ${row + 1}`},
    })))]));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin); await ui.open(path);
    await ui.goTo("A2000");
    const leadingRow = async (percent: number) => {
      await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))`);
      // The same one-pixel inset into the body at every scale. Observe the
      // selected address through the Name box, using normal grid hit testing.
      const point = await view.evaluate(`(() => {
        const rect = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect();
        return {x: rect.left + 50 * ${percent / 100} + 1, y: rect.top + 24 * ${percent / 100} + 1};
      })()`) as {x: number; y: number};
      await view.click(point.x, point.y);
      await ui.wait(`/^[A-Z]+[1-9][0-9]*$/.test(document.querySelector('[data-testid="active-cell-label"]')?.value ?? '')`);
      const address = await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').value`) as string;
      const row = Number(address.match(/[0-9]+$/)![0]);
      expect(row).toBeGreaterThan(1900); expect(row).toBeLessThanOrEqual(2000);
      expect(await view.evaluate(`(() => {
        const offsets = [];
        for (let node = document.querySelector('[data-testid="workbook-grid"]'); node; node = node.parentElement)
          offsets.push(node.scrollTop);
        return offsets.length > 0 && offsets.every(offset => offset === 0) && document.scrollingElement.scrollTop === 0;
      })()`)).toBe(true);
      return row;
    };
    const before = await leadingRow(100);
    for (const percent of [90, 80, 70, 60, 50]) {
      await view.click('[data-testid="status-bar"] button[aria-label="Zoom out"]');
      await ui.wait(`document.querySelector('${reset}')?.textContent.trim()`, `${percent}%`);
      expect(Math.abs(await leadingRow(percent) - before)).toBeLessThanOrEqual(1);
    }
    await view.click(reset); await ui.wait(`document.querySelector('${reset}')?.textContent.trim()`, "100%");
    expect(Math.abs(await leadingRow(100) - before)).toBeLessThanOrEqual(1);
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 60000);

// Opt-in benchmark: serve a HEAD production build and set MSHEET_ZOOM_BASELINE_ORIGIN to compare paired samples.
test.skipIf(!Bun.env.MSHEET_ZOOM_BASELINE_ORIGIN)("compares paired zoom-in click-to-paint medians at 110 percent on a generated 100000-cell sheet", async () => {
  const server = await startCompiledWorkbookServer(), directory = await mkdtemp(join(tmpdir(), "msheet-zoom-bench-"));
  try {
    const path = join(directory, "large-zoom.xlsx");
    await Bun.write(path, await xlsx([sheet("Large", "100", Array.from({length: 100000}, (_, index) => ({
      row: Math.floor(index / 20), col: index % 20, value: {kind: "number" as const, value: index},
    })))]));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin); await ui.open(path);
    const baselineOrigin = Bun.env.MSHEET_ZOOM_BASELINE_ORIGIN;
    if (!baselineOrigin) throw Error("SHEETZOOM paired comparison requires MSHEET_ZOOM_BASELINE_ORIGIN pointing to a served HEAD production build.");
    await using baselineView = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const baselineUi = await importedInsertionBrowser(baselineView, baselineOrigin);
    await baselineUi.open(path);
    const measure = async (view: Bun.WebView, ui: Awaited<ReturnType<typeof importedInsertionBrowser>>) => {
      await view.click(reset); await ui.wait(`document.querySelector('${reset}')?.textContent.trim()`, "100%"); await ui.saved();
      const paint = await view.evaluate(`new Promise((resolve, reject) => {
        const prototype = CanvasRenderingContext2D.prototype, original = prototype.fillRect, start = performance.now();
        const timeout = setTimeout(() => {prototype.fillRect = original; reject(Error('No grid paint after zoom'));}, 8000);
        prototype.fillRect = function(...args) {
          const result = original.apply(this, args);
          if (this.canvas.getAttribute?.('data-testid') === 'grid-viewport-canvas'
            && Math.abs(args[2] - 110) < 0.000001 && Math.abs(args[3] - 26.4) < 0.000001) {
            prototype.fillRect = original; clearTimeout(timeout);
            requestAnimationFrame(() => resolve({elapsed: performance.now() - start, width: args[2], height: args[3]}));
          }
          return result;
        };
        // A stale draw must not resolve the measurement.
        const context = document.querySelector('[data-testid="grid-viewport-canvas"]').getContext('2d');
        context.fillRect(0, 0, 100, 24);
        document.querySelector('${zoomIn}').click();
      })`) as {elapsed: number; width: number; height: number};
      expect(paint.width).toBeCloseTo(110, 8); expect(paint.height).toBeCloseTo(26.4, 8);
      await ui.wait(`document.querySelector('${reset}')?.textContent.trim()`, "110%"); await ui.saved();
      return paint.elapsed;
    };
    const timings: number[] = [], baseline: number[] = [];
    for (let sample = 0; sample < 5; sample++) {
      if (sample % 2 === 0) baseline.push(await measure(baselineView, baselineUi));
      timings.push(await measure(view, ui));
      if (sample % 2 !== 0) baseline.push(await measure(baselineView, baselineUi));
    }
    expect(timings).toHaveLength(5);
    for (const elapsed of timings) {expect(Number.isFinite(elapsed)).toBe(true); expect(elapsed).toBeGreaterThan(0);}
    const median = (values: number[]) => [...values].sort((a, b) => a - b)[2];
    console.log("SHEETZOOM click-to-painted-frame ms (100000 cells):", JSON.stringify(timings), "median:", median(timings));
    expect(baseline).toHaveLength(5);
    for (const elapsed of baseline) {expect(Number.isFinite(elapsed)).toBe(true); expect(elapsed).toBeGreaterThan(0);}
    console.log("SHEETZOOM paired HEAD ms:", JSON.stringify(baseline), "median:", median(baseline), "ratio:", median(timings) / median(baseline));
    expect(median(timings) / median(baseline)).toBeLessThanOrEqual(1.5);

  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 120000);
