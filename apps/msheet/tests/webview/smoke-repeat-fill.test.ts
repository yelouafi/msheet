import {expect, test} from "bun:test";
import {mkdir} from "node:fs/promises";
import {resolve} from "node:path";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {nativeWorkbookBrowser} from "./native-browser";
import {openDiskWorkbook, runMenuCommand} from "./workbook-test-controls";

test("accounting and leader fill paint at the cell edges and print with a flexible gap", async () => {
  const output = resolve(import.meta.dir, "../../../../.tmp/ux/repeat-fill");
  await mkdir(output, {recursive: true});
  const source = resolve(output, "Repeat fill.msheet");
  const runtime = createWorkbookRuntime({rows: 4, cols: 3, settings: {locale: "en-US"}}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "-1234.5"}, {row: 1, col: 0, input: "1235"}]},
      {kind: "cells.format", sheetId: "sheet-1", writes: [
        {row: 0, col: 0, format: {displayFormat: String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`, align: "center"}},
        {row: 1, col: 0, format: {displayFormat: "*-0", wrapStyle: "wrap"}},
      ]},
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 200}]},
    ]})).status).toBe("committed");
    await Bun.write(source, (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes);
  } finally {runtime.dispose();}
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width: 1100, height: 800, dataStore: "ephemeral", backend: {type: "chrome", url: false}});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    await view.evaluate(`(() => {window.__fillPaint = [];
      const original = CanvasRenderingContext2D.prototype.fillText;
      CanvasRenderingContext2D.prototype.fillText = function(text, x, y, ...rest) {
        window.__fillPaint.push({text: String(text), x, y, align: this.textAlign, width: this.measureText(String(text)).width});
        return original.call(this, text, x, y, ...rest);
      };})()`);
    await openDiskWorkbook(view, source); await ui.saved();
    await ui.wait(`window.__fillPaint.some(p => p.text === '1,234.50   ') && window.__fillPaint.some(p => p.text === '1235')`);
    const rows = await view.evaluate(`(() => {
      const amount = window.__fillPaint.findLast(p => p.text === '1,234.50   ');
      const number = window.__fillPaint.findLast(p => p.text === '1235');
      return [
        [window.__fillPaint.findLast(p => p.text === '-' && p.y === amount.y), amount],
        [window.__fillPaint.findLast(p => /^-{2,}$/.test(p.text) && p.y === number.y), number]
      ];})()`) as {text: string; x: number; y: number; width: number; align: string}[][];
    expect(rows).toHaveLength(2); expect(rows[0]).toHaveLength(2); expect(rows[1]).toHaveLength(2);
    expect(rows[0].map(p => p.text)).toEqual(["-", "1,234.50   "]);
    expect(rows[1][0].text).toMatch(/^-{2,}$/); expect(rows[1][1].text).toBe("1235");
    for (const [before, after] of rows) {
      expect(before.align).toBe("left"); expect(after.align).toBe("left");
      expect(after.x + after.width - rows[0][0].x).toBeCloseTo(192, 4);
      expect(before.x + before.width).toBeLessThanOrEqual(after.x);
    }
    expect(Math.abs(rows[1][0].x + rows[1][0].width - rows[1][1].x)).toBeLessThanOrEqual(0.5);
    await Bun.write(resolve(output, "grid.png"), await view.screenshot({format: "png"}));
    await runMenuCommand(view, "print");
    await ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy')`, "false");
    expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="print-cell-text"]')).map(node => {
      const spans = [...node.querySelectorAll('span')], after = spans[2].getBoundingClientRect(), box = node.getBoundingClientRect();
      return {before: spans[0].textContent, after: spans[2].textContent,
        rightGap: Math.round((box.right - after.right) / (box.width / parseFloat(getComputedStyle(node).width))), flex: getComputedStyle(spans[1]).flexGrow};
    })`)).toEqual([{before: "-", after: "1,234.50   ", rightGap: 4, flex: "1"}, {before: "", after: "1235", rightGap: 4, flex: "1"}]);
    await Bun.write(resolve(output, "print.png"), await view.screenshot({format: "png"}));
  } catch (error) {
    await Bun.write(resolve(output, "failure.png"), await view.screenshot({format: "png"})); throw error;
  } finally {server.server.stop(true);}
}, 60000);
