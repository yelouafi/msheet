import {expect, test} from "bun:test";
import {mkdtemp, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join} from "node:path";
import {writeXlsx, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {importedInsertionBrowser} from "./imported-insertion-browser";
import {runMenuCommand} from "./workbook-test-controls";

test("matches grid wrap widths for indent, numeric icons, long words and rich text at 100 and 50 percent print scale", async () => {
  const directory = await mkdtemp(join(tmpdir(), "msheet-print-wrap-width-"));
  const server = await startCompiledWorkbookServer();
  try {
    const word = "iiiiiiiiiiiiiiiiiiii";
    const numericDisplay = "iiiiiiiiiiiiiiii";
    const fontFamily = "ReflowBrowserFixture";
    // Reference is grid zoom 100%: grid zoom does not scale padding, indent or icon slots.
    // The repository's original row-reflow.woff controls every displayed glyph:
    // i has a 600/1000 em advance, or 9px at 15px (an integer size survives normalization).
    // No spaces occur at boundaries. Indent/rich: 101-8-24=69px, 7i=63 fits (6px slack),
    // 8i=72 misses by 3px. Old print: 101-8=93px, 10i=90 fits => 20i takes 2 lines instead of 3.
    // Numeric icon display is a 16i literal number format (underlying value remains 9).
    // Icon: 98-8-20=70px; 7i=63 fits, 8i=72 misses by 2px.
    // Old 17px slot leaves 73px => 8i fits and 16i takes 2 lines instead of 3.
    // Long word: 77-8=69px, same 6px/3px margins; old flex auto min-width leaves 1 line.
    // Custom 96px row fits all three lines, including the icon case: automatic
    // row height does not reserve an icon slot and is deliberately not the oracle here.
    const colors = ["#123456", "#654321", "#345678", "#876543", "#456789", "#987654"];
    const sheet: XlsxCoreWorksheetRecord = {name: "Print wrap width", visibility: "visible", showGridlines: true,
      zoomScale: "100", zoomScaleNormal: "100", frozenRows: 0, frozenColumns: 0, merges: [],
      // Adapter converts Excel widths with round(width*7+5), heights with round(pt*4/3).
      columns: [{min: 0, max: 0, width: 96 / 7}, {min: 1, max: 1, width: 93 / 7},
        {min: 2, max: 2, width: 72 / 7}, {min: 3, max: 5, width: 96 / 7}],
      rows: [{index: 0, height: 72}],
      conditionalFormats: [{ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], priority: 1, stopIfTrue: false,
        condition: {type: "iconSet", iconSet: "3Arrows", thresholds: [
          {type: "number", value: 3, inclusive: true}, {type: "number", value: 6, inclusive: true},
        ], reverse: false, showValue: true}}],
      cells: [
        {row: 0, col: 0, styleIndex: 1, value: {kind: "string", value: word}},
        {row: 0, col: 1, styleIndex: 2, value: {kind: "number", value: 9}},
        {row: 0, col: 2, styleIndex: 3, value: {kind: "string", value: word}},
        {row: 0, col: 3, styleIndex: 4, value: {kind: "string", value: word,
          runs: [{text: word, font: {family: fontFamily, size: 15, color: colors[3]}}]}},
        {row: 0, col: 4, styleIndex: 5, value: {kind: "string", value: word}},
        {row: 0, col: 5, styleIndex: 6, value: {kind: "string", value: "iiiii"}},
      ]};
    expect(sheet.cells).toHaveLength(6); expect(sheet.columns).toHaveLength(4);
    expect(sheet.rows).toHaveLength(1); expect(sheet.conditionalFormats).toHaveLength(1);
    const path = join(directory, "print-wrap-width.xlsx");
    await Bun.write(path, await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
      defaultFont: {family: fontFamily, size: 15}, styles: [{font: {family: fontFamily, size: 15}},
        {font: {family: fontFamily, size: 15, color: colors[0]}, alignment: {horizontal: "left", indent: 2, wrapText: true}},
        {font: {family: fontFamily, size: 15, color: colors[1]}, numberFormat: '"iiiiiiiiiiiiiiii"', alignment: {wrapText: true}},
        {font: {family: fontFamily, size: 15, color: colors[2]}, alignment: {wrapText: true}},
        {font: {family: fontFamily, size: 12, color: colors[3]}, alignment: {horizontal: "left", indent: 2, wrapText: true}},
        {font: {family: fontFamily, size: 15, color: colors[4]}, alignment: {horizontal: "right", indent: 2, wrapText: true}},
        {font: {family: fontFamily, size: 15, color: colors[5]}, alignment: {horizontal: "right", indent: 2}},
      ], sheets: [sheet]}));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin);
    const fontBytes = Buffer.from(await Bun.file(new URL("./fixtures/row-reflow.woff", import.meta.url)).arrayBuffer()).toString("base64");
    expect(await view.evaluate(`(async () => {
      const font = new FontFace(${JSON.stringify(fontFamily)}, 'url(data:font/woff;base64,${fontBytes})');
      document.fonts.add(await font.load()); await document.fonts.ready; return font.status;
    })()`)).toBe("loaded");
    await view.evaluate(`(() => {
      window.__wrapWidthPaint = {};
      const original = CanvasRenderingContext2D.prototype.fillText;
      CanvasRenderingContext2D.prototype.fillText = function(text, x, y, ...rest) {
        const color = String(this.fillStyle);
        if (${JSON.stringify(colors)}.includes(color) && String(text).trim()) {
          const lines = window.__wrapWidthPaint[color] ?? [];
          // All fixtures have one plain run per line; rewind at the next complete paint.
          if (lines.length && y <= lines[lines.length - 1].y) lines.length = 0;
          lines.push({text: String(text), y, anchor: x, inkRight: x + this.measureText(String(text)).actualBoundingBoxRight}); window.__wrapWidthPaint[color] = lines;
        }
        return original.call(this, text, x, y, ...rest);
      };
    })()`);
    const widths = await view.evaluate(`(() => {const ctx = document.createElement('canvas').getContext('2d');
      ctx.font = '15px ReflowBrowserFixture';
      return [ctx.measureText('iiiiiii').width, ctx.measureText('iiiiiiii').width];})()`) as number[];
    expect(widths).toHaveLength(2); expect(widths[0]).toBeCloseTo(63, 2); expect(widths[1]).toBeCloseTo(72, 2);
    await ui.open(path);
    await ui.wait(`Object.keys(window.__wrapWidthPaint).length === 6`);
    expect(await view.evaluate(`document.querySelector('[data-testid="status-bar"] button[aria-label="Reset zoom to 100%"]')?.textContent.trim()`)).toBe("100%");
    const saved = await ui.document(); expect(saved.sheetOrder).toHaveLength(1);
    const imported = saved.sheets[saved.sheetOrder[0]];
    expect(imported.cells).toHaveLength(6);
    expect(imported.columnWidths).toEqual({0: 101, 1: 98, 2: 77, 3: 101, 4: 101, 5: 101});
    expect(imported.rowHeights).toEqual({0: 96});
    expect(imported.cells.map(cell => [cell.row, cell.col, cell.data.format?.wrapStyle])).toEqual([
      [0, 0, "wrap"], [0, 1, "wrap"], [0, 2, "wrap"], [0, 3, "wrap"], [0, 4, "wrap"], [0, 5, undefined],
    ]);
    expect(imported.cells[0].data.format).toMatchObject({align: "left", indent: 2, fontFamily: "ReflowBrowserFixture"});
    expect(imported.cells[3].data.format).toMatchObject({align: "left", indent: 2, fontFamily: "ReflowBrowserFixture"});
    expect(imported.cells[1].data).toMatchObject({content: {kind: "literal", value: {kind: "number", value: 9}},
      format: {displayFormat: '"iiiiiiiiiiiiiiii"', fontFamily: "ReflowBrowserFixture", fontSize: 15}});
    expect(imported.conditionalFormats).toHaveLength(1);
    expect(imported.conditionalFormats[0].ranges).toEqual([{start: {row: 0, col: 1}, end: {row: 0, col: 1}}]);
    // The XLSX adapter omits the default inclusive, reverse and showValue flags.
    expect(imported.conditionalFormats[0].condition).toEqual({type: "iconSet", iconSet: "3Arrows", thresholds: [
      {type: "number", value: 3}, {type: "number", value: 6},
    ]});
    const painted = await view.evaluate(`${JSON.stringify(colors)}.map(color => window.__wrapWidthPaint[color])`) as {text: string; y: number; anchor: number; inkRight: number}[][];
    expect(painted).toHaveLength(6);
    expect(painted.map(lines => lines.length)).toEqual([3, 3, 3, 3, 3, 1]);
    expect(imported.cells[4].data.format).toMatchObject({align: "right", indent: 2, wrapStyle: "wrap"});
    expect(imported.cells[5].data.format).toMatchObject({align: "right", indent: 2});
    // E/F begin at sheet x=377/478. Both right anchors are 101-4-24=73px.
    expect(painted[4].map(line => line.anchor - 377)).toEqual([73, 73, 73]);
    expect(painted[5].map(line => line.anchor - 478)).toEqual([73]);
    const gridRightInk = painted.map((lines, index) => lines.map(line => line.inkRight - [0, 101, 199, 276, 377, 478][index]));
    // Numeric display really wraps in grid paint (not a string bearing an inapplicable icon rule).
    expect(painted[1].map(line => line.text)).toEqual(["iiiiiii", "iiiiiii", "ii"]);
    const gridLines = painted.map(lines => new Set(lines.map(line => Number(line.y.toFixed(4)))).size);
    expect(gridLines).toEqual([3, 3, 3, 3, 3, 1]);
    await runMenuCommand(view, "print");
    const ready = () => ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy') === 'false' && !document.querySelector('[role="alert"]')`);
    for (const percentage of [100, 50]) {
      await ready();
      await view.evaluate(`(() => {const select = document.querySelector('[data-testid="print-scaling"]');
        select.value = ${JSON.stringify(percentage === 100 ? "actual" : "percentage")}; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
      await ready();
      if (percentage === 50) {
        await view.evaluate(`(() => {const input = Array.from(document.querySelectorAll('label'))
          .find(label => label.textContent.trim() === '%').querySelector('input');
          Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '50');
          input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new Event('change', {bubbles: true})); input.blur();})()`);
        await ready();
      }
      expect(await view.evaluate(`document.querySelectorAll('[data-testid="print-preview-page"]').length`)).toBe(1);
      expect(await view.evaluate(`document.querySelectorAll('[data-testid="print-icon-set"]').length`)).toBe(1);
      const printed = await view.evaluate(`(() => {
        return Array.from(document.querySelectorAll('[data-testid="print-cell-text"]')).map(container => {
          const wrapper = container.firstElementChild, walker = document.createTreeWalker(wrapper, NodeFilter.SHOW_TEXT), lines = [];
          const ctx = document.createElement('canvas').getContext('2d'); ctx.textAlign = 'left';
          let node;
          while ((node = walker.nextNode())) for (let index = 0; index < node.length; index++) {
            if (!node.textContent[index].trim()) continue;
            const range = document.createRange(); range.setStart(node, index); range.setEnd(node, index + 1);
            for (const rect of range.getClientRects()) {
              let line = lines.find(line => Math.abs(line.top - rect.top) < 0.5);
              if (!line) {line = {top: rect.top, right: -Infinity}; lines.push(line);}
              // Range rectangles include the glyph advance; compare the ink at each line end.
              ctx.font = getComputedStyle(node.parentElement).font;
              const glyph = ctx.measureText(node.textContent[index]);
              line.right = Math.max(line.right, rect.right + glyph.actualBoundingBoxRight - glyph.width);
            }
          }
          const clip = container.closest('[data-testid="print-cell-text-clip"]');
          const cell = document.querySelector('[data-testid="print-cell"][data-row="' + clip.dataset.row + '"][data-col="' + clip.dataset.col + '"]');
          return {inkRightByLine: lines.sort((a, b) => a.top - b.top).map(line => line.right - cell.getBoundingClientRect().left),
            text: container.textContent, lines: lines.length, height: wrapper.getBoundingClientRect().height,
            rowHeight: container.getBoundingClientRect().height, runCount: wrapper.children.length,
            size: parseFloat(getComputedStyle(wrapper.firstElementChild ?? container).fontSize)};
        });
      })()`) as {inkRightByLine: number[]; text: string; lines: number; height: number; rowHeight: number; runCount: number; size: number}[];
      expect(printed).toHaveLength(6);
      expect(printed.map(cell => cell.runCount)).toEqual([0, 0, 0, 1, 0, 0]);
      expect(printed.map(cell => cell.text)).toEqual([word, numericDisplay, word, word, word, "iiiii"]);
      for (let index = 0; index < 6; index++) {
        expect(printed[index].lines).toBe(gridLines[index]);
        expect(printed[index].size).toBeCloseTo(percentage === 100 ? 15 : 7.5, 4);
        expect(printed[index].rowHeight).toBeCloseTo(percentage === 100 ? 96 : 48, 2);
        expect(printed[index].height).toBeLessThanOrEqual(printed[index].rowHeight);
      }
      for (let index = 0; index < 6; index++) {
        expect(printed[index].inkRightByLine).toHaveLength(gridLines[index]);
        for (let line = 0; line < gridLines[index]; line++) {
          expect(printed[index].inkRightByLine[line] / (percentage / 100)).toBeCloseTo(gridRightInk[index][line], 0);
        }
      }
    }
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 60000);
