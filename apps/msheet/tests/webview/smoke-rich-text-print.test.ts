import {expect, test} from "bun:test";
import {mkdir, mkdtemp, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join, resolve} from "node:path";
import {writeXlsx, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {importedInsertionBrowser} from "./imported-insertion-browser";
import {runMenuCommand} from "./workbook-test-controls";

test("prints imported rich spans with their computed fonts, colour, decorations and script shifts", async () => {
  const directory = await mkdtemp(join(tmpdir(), "msheet-rich-print-"));
  const server = await startCompiledWorkbookServer();
  try {
    const wrapped = "wrapped words wrapped words wrapped words";
    const midWord = "uninterruptedlongword repeated words uninterruptedlongword";
    const sheet: XlsxCoreWorksheetRecord = {name: "Rich print", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, merges: [], columns: [], rows: [], cells: [
        {row: 0, col: 0, value: {kind: "string", value: "Bold Large9", runs: [
          {text: "Bold ", font: {bold: true}}, {text: "Large", font: {size: 20, color: "#ff0000", italic: true, underline: "single"}},
          {text: "9", font: {vertAlign: "superscript"}},
        ]}},
        {row: 1, col: 0, styleIndex: 1, value: {kind: "string", value: wrapped, runs: [{text: wrapped, font: {size: 18}}]}},
        {row: 2, col: 0, styleIndex: 2, value: {kind: "string", value: midWord}},
        {row: 3, col: 0, styleIndex: 2, value: {kind: "string", value: midWord, runs: [
          {text: midWord.slice(0, 8), font: {size: 18, color: "#ff0000"}},
          {text: midWord.slice(8), font: {size: 18, color: "#0000ff"}},
        ]}},
      ]};
    // A one-run "no underline" XLSX string canonicalises to plain text on import, so the hyperlink
    // run-underline case is covered headlessly (print view model and WorkbookPrintPreview.rich-text.dom).
    expect(sheet.cells).toHaveLength(4);
    const path = join(directory, "rich-print.xlsx");
    await Bun.write(path, await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
      defaultFont: {family: "Arial", size: 13}, styles: [{font: {family: "Arial", size: 13}},
        {font: {family: "Arial", size: 13}, alignment: {wrapText: true}},
        {font: {family: "Calibri", size: 18}, alignment: {wrapText: true}}], sheets: [sheet]}));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin); await ui.open(path);
    await runMenuCommand(view, "print");
    await ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy') === 'false' && !document.querySelector('[role="alert"]')`);
    const result = await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="print-cell-text"]')).map(container => ({
      text: container.textContent, height: container.firstElementChild.getBoundingClientRect().height, decoration: getComputedStyle(container).textDecorationLine,
      whiteSpace: getComputedStyle(container.firstElementChild).whiteSpace,
      spans: Array.from(container.firstElementChild.children).map(outer => {const span = outer.firstElementChild ?? outer; const style = getComputedStyle(span); return {
        text: span.textContent, display: style.display, family: style.fontFamily.replaceAll('"', ''), size: parseFloat(style.fontSize), weight: style.fontWeight,
        italic: style.fontStyle, color: style.color, decoration: style.textDecorationLine, align: style.verticalAlign, position: style.position, top: parseFloat(style.top),
      };}),
    }))`) as {text: string; height: number; decoration: string; whiteSpace: string; spans: {text: string; display: string; family: string; size: number; weight: string; italic: string; color: string; decoration: string; align: string; position: string; top: number}[]}[];
    expect(result).toHaveLength(4); expect(result.map(cell => cell.text)).toEqual(["Bold Large9", wrapped, midWord, midWord]);
    expect(result[0].spans).toHaveLength(3);
    // Partial XLSX run fonts complete against workbook font 0 (Calibri 11), as in the row-height smoke.
    expect(result[0].spans.map(span => [span.text, span.family, span.weight, span.italic, span.decoration])).toEqual([
      ["Bold ", "Calibri", "700", "normal", "none"], ["Large", "Calibri", "400", "italic", "underline"], ["9", "Calibri", "400", "normal", "none"],
    ]);
    expect(result[0].spans[0].size).toBeCloseTo(11, 4); expect(result[0].spans[1].size).toBeCloseTo(20, 4);
    expect(result[0].spans[1].color).toBe("rgb(255, 0, 0)");
    expect(result[0].spans[2].size).toBeCloseTo(7.333333, 4); expect(result[0].spans[2].align).toBe("baseline");
    expect(result[0].spans[2].position).toBe("relative"); expect(result[0].spans[2].top).toBeCloseTo(-3.666667, 4);
    expect(result[1].spans).toHaveLength(1); expect(result[1].spans[0].size).toBeCloseTo(18, 4);
    expect(result[1].whiteSpace).toBe("pre-wrap");
    expect(result[2].spans).toHaveLength(0); expect(result[3].spans).toHaveLength(2);
    expect(result[3].spans.map(span => span.display)).toEqual(["inline", "inline"]);
    expect(result[3].spans.map(span => [span.family, span.size, span.weight, span.italic])).toEqual([
      ["Calibri", 18, "400", "normal"], ["Calibri", 18, "400", "normal"],
    ]);
    expect(result[2].whiteSpace).toBe("pre-wrap"); expect(result[3].whiteSpace).toBe("pre-wrap");
    expect(result[2].height).toBeGreaterThan(22.5);
    expect(result[3].height).toBeCloseTo(result[2].height, 4);
    const output = resolve(import.meta.dir, "../../../../.tmp"); await mkdir(output, {recursive: true});
    await Bun.write(resolve(output, "rich-text-print.png"), await view.screenshot({format: "png"}));
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 60000);

test("fills automatic wrapped rows with grid line boxes at actual, fit-page and fifty-percent scales", async () => {
  const directory = await mkdtemp(join(tmpdir(), "msheet-print-line-height-"));
  const server = await startCompiledWorkbookServer();
  try {
    const wrapped = "Amber birch cedar daisy elm fern";
    // Every group has both scripts; wrapping and explicit newlines each retain
    // an 18px nominal script on every line, above an 11px base run.
    const scriptRuns = Array.from({length: 12}, (_, index) => [
      {text: index === 0 ? "x" : index % 4 === 0 ? "\nx" : " x", font: {family: "Calibri", size: 11}},
      {text: "2", font: {family: "Calibri", size: 18, vertAlign: "superscript" as const}},
      {text: "3", font: {family: "Calibri", size: 18, vertAlign: "subscript" as const}},
    ]).flat();
    expect(scriptRuns).toHaveLength(36);
    // Match the scripts' nominal size in the base runs to expose inline-box
    // drift that the smaller 11px base above does not reveal.
    const equalNominalRuns = scriptRuns.map(run => ({...run, font: {...run.font, size: 18}}));
    expect(equalNominalRuns).toHaveLength(36);
    const sheet: XlsxCoreWorksheetRecord = {name: "Print line height", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, merges: [], columns: [], rows: [], cells: [
        {row: 0, col: 0, styleIndex: 1, value: {kind: "string", value: wrapped}},
        // A larger cell base font must not add a strut to the 18px rich lines.
        {row: 1, col: 0, styleIndex: 2, value: {kind: "string", value: wrapped, runs: [
          {text: wrapped, font: {family: "Calibri", size: 18, color: "#654321"}},
        ]}},
        {row: 2, col: 0, styleIndex: 3, value: {kind: "string", value: scriptRuns.map(run => run.text).join(""), runs: scriptRuns}},
        {row: 3, col: 0, styleIndex: 0, value: {kind: "string", value: "Centred"}},
        {row: 4, col: 0, styleIndex: 3, value: {kind: "string", value: equalNominalRuns.map(run => run.text).join(""), runs: equalNominalRuns}},
        // Force fit-page below 100% without changing either wrapped cell's width.
        {row: 0, col: 9, value: {kind: "string", value: "Fit boundary"}},
      ]};
    expect(sheet.cells).toHaveLength(6); expect(sheet.rows).toHaveLength(0);
    const path = join(directory, "print-line-height.xlsx");
    await Bun.write(path, await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
      defaultFont: {family: "Calibri", size: 13}, styles: [
        {font: {family: "Calibri", size: 13}},
        {font: {family: "Calibri", size: 18, color: "#123456"}, alignment: {wrapText: true}},
        {font: {family: "Calibri", size: 30}, alignment: {wrapText: true}},
        {font: {family: "Calibri", size: 11}, alignment: {wrapText: true}},
      ], sheets: [sheet]}));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin);
    await view.evaluate(`(() => {
      window.__printGridLines = {};
      const original = CanvasRenderingContext2D.prototype.fillText;
      CanvasRenderingContext2D.prototype.fillText = function(text, x, y, ...rest) {
        const color = String(this.fillStyle);
        if (['#123456', '#654321'].includes(color) && String(text).trim()) {
          // Keep the last full paint of each cell, after automatic heights settle.
          if (String(text).startsWith('Amber')) window.__printGridLines[color] = [];
          window.__printGridLines[color]?.push({text: String(text), y});
        }
        return original.call(this, text, x, y, ...rest);
      };
    })()`);
    await ui.open(path);
    await ui.wait(`Object.keys(window.__printGridLines).length === 2`);
    let saved = await ui.document();
    for (let attempt = 0; attempt < 100 && [0, 1, 2, 4].some(row => !saved.sheets[saved.sheetOrder[0]].rowHeights[row]); attempt++) {
      await Bun.sleep(20); saved = await ui.document();
    }
    expect(saved.sheetOrder).toHaveLength(1);
    const model = saved.sheets[saved.sheetOrder[0]];
    expect(model.cells).toHaveLength(6);
    const gridLines = await view.evaluate(`['#123456', '#654321'].map(color =>
      [...new Set(window.__printGridLines[color].map(line => Number(line.y.toFixed(4))))].length)` ) as number[];
    expect(gridLines).toHaveLength(2);
    expect(gridLines[0]).toBeGreaterThan(1); expect(gridLines[1]).toBeGreaterThan(1);
    // 18px -> 28px line box; the default 24px row contributes a 4px vertical inset.
    const gridInset = (model.defaultRowHeight ?? 24) - 20;
    expect(gridInset).toBe(4);
    expect(model.rowHeights[0]).toBe(gridLines[0] * 28 + 4);
    expect(model.rowHeights[1]).toBe(gridLines[1] * 28 + 4);
    await runMenuCommand(view, "print");
    const ready = () => ui.wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy') === 'false' && !document.querySelector('[role="alert"]')`);
    await ready();
    const measure = () => view.evaluate(`(() => {
      const page = document.querySelector('[data-testid="print-preview-page"]');
      return [0, 1, 2, 3, 4].map(row => {
        const container = page.querySelector('[data-testid="print-cell-text-clip"][data-row="' + row + '"][data-col="0"] [data-testid="print-cell-text"]');
        const wrapper = container.firstElementChild;
        const walker = document.createTreeWalker(wrapper, NodeFilter.SHOW_TEXT), tops = [];
        let node;
        while ((node = walker.nextNode())) for (let index = 0; index < node.length; index++) {
          // Script glyph tops differ by design. The unshifted x runs expose
          // the actual line pitch without confusing glyph shifts with lines.
          if ((row === 2 || row === 4) && !node.parentElement.textContent.includes('x')) continue;
          if (!node.textContent[index].trim()) continue;
          const range = document.createRange(); range.setStart(node, index); range.setEnd(node, index + 1);
          const rect = range.getBoundingClientRect();
          if (!tops.some(top => Math.abs(top - rect.top) < 1)) tops.push(rect.top);
        }
        tops.sort((a, b) => a - b);
        const segments = Array.from(wrapper.children);
        const scriptLineCounts = [1, 2].map(kind => {
          const tops = segments.filter((_, index) => index % 3 === kind).map(span => {
            const range = document.createRange(); range.selectNodeContents(span);
            return range.getBoundingClientRect().top;
          });
          return new Set(tops.map(top => Number(top.toFixed(2)))).size;
        });
        const box = container.getBoundingClientRect(), textBox = wrapper.getBoundingClientRect();
        return {row, lines: tops.length, lineTops: tops, scriptLineCounts,
          above: textBox.top - box.top, below: box.bottom - textBox.bottom, textHeight: wrapper.getBoundingClientRect().height,
          rowHeight: container.getBoundingClientRect().height,
          lineHeight: parseFloat(getComputedStyle(segments[0] ?? container).lineHeight),
          size: parseFloat(getComputedStyle(container).fontSize),
          runSizes: segments.map(span => parseFloat(getComputedStyle(span.firstElementChild ?? span).fontSize)),
          runNominalSizes: segments.map(span => parseFloat(getComputedStyle(span).fontSize)),
          runLineHeights: segments.map(span => parseFloat(getComputedStyle(span).lineHeight)),
        };
      });
    })()`) as Promise<{row: number; lines: number; lineTops: number[]; scriptLineCounts: number[]; above: number; below: number; textHeight: number; rowHeight: number; lineHeight: number;
      size: number; runSizes: number[]; runNominalSizes: number[]; runLineHeights: number[]}[]>;
    for (const scaling of ["actual", "fit-page", "percentage"]) {
      await view.evaluate(`(() => {const select = document.querySelector('[data-testid="print-scaling"]');
        select.value = ${JSON.stringify(scaling)}; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
      await ready();
      if (scaling === "percentage") {
        await view.evaluate(`(() => {const input = Array.from(document.querySelectorAll('label'))
          .find(label => label.textContent.trim() === '%').querySelector('input');
          Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '50'); input.dispatchEvent(new Event('input', {bubbles: true}));
          input.dispatchEvent(new Event('change', {bubbles: true})); input.blur();})()`);
        await ready();
      }
      const measured = await measure(); expect(measured).toHaveLength(5);
      const scale = measured[0].size / 18;
      if (scaling === "actual") expect(scale).toBeCloseTo(1, 5);
      else if (scaling === "percentage") expect(scale).toBeCloseTo(0.5, 5);
      else {expect(scale).toBeGreaterThan(0); expect(scale).toBeLessThan(1);}
      for (const row of [0, 1]) {
        const cell = measured[row];
        expect(cell.lines).toBe(gridLines[row]);
        expect(cell.lineHeight).toBeCloseTo(28 * scale, 2);
        expect(Math.abs(cell.textHeight - cell.lines * 28 * scale)).toBeLessThanOrEqual(row === 1 ? cell.lines : 1);
        expect(Math.abs(cell.rowHeight - cell.textHeight - gridInset * scale)).toBeLessThanOrEqual(1);
      }
      for (const row of [2, 4]) {
        const script = measured[row], equalNominal = row === 4;
        expect(script.runSizes).toHaveLength(36); expect(script.runLineHeights).toHaveLength(36);
        expect(script.runNominalSizes).toHaveLength(36);
        expect(script.lines).toBeGreaterThanOrEqual(3); expect(script.lineTops).toHaveLength(script.lines);
        expect(script.scriptLineCounts).toEqual([script.lines, script.lines]);
        for (let index = 0; index < 36; index++) {
          const isScript = index % 3 !== 0;
          expect(script.runSizes[index]).toBeCloseTo((isScript ? 12 : equalNominal ? 18 : 11) * scale, 2);
          expect(script.runNominalSizes[index]).toBeCloseTo((isScript || equalNominal ? 18 : 11) * scale, 2);
          expect(script.runLineHeights[index]).toBeCloseTo((isScript || equalNominal ? 28 : 17) * scale, 2);
        }
        for (let index = 1; index < script.lineTops.length; index++) {
          const pitch = script.lineTops[index] - script.lineTops[index - 1];
          if (equalNominal) expect(Math.abs(pitch - 28 * scale)).toBeLessThanOrEqual(0.5);
          else expect(pitch).toBeCloseTo(28 * scale, 1);
        }
        const overshoot = script.textHeight - script.lines * 28 * scale;
        console.log(`PLH ${scaling}: scale=${scale}, ${equalNominal ? "equal" : "larger"}-nominal script overshoot=${overshoot}px`);
        expect(Math.abs(overshoot)).toBeLessThanOrEqual(0.5);
        expect(script.textHeight - script.rowHeight).toBeLessThanOrEqual(0.5);
      }
      if (scaling !== "fit-page") {
        const centred = measured[3], half = scaling === "percentage";
        expect(centred.lines).toBe(1);
        expect(centred.rowHeight).toBeCloseTo(half ? 12 : 24, 1);
        expect(centred.textHeight).toBeCloseTo(half ? 10 : 20, 1);
        expect(centred.above).toBeCloseTo(half ? 1 : 2, 1);
        expect(centred.below).toBeCloseTo(half ? 1 : 2, 1);
      }
      const output = resolve(import.meta.dir, "../../../../.tmp"); await mkdir(output, {recursive: true});
      await Bun.write(resolve(output, `rich-text-print-line-height-${scaling}.png`), await view.screenshot({format: "png"}));
    }
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 60000);
