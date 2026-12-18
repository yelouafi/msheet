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
      spans: Array.from(container.querySelectorAll('span > span')).map(span => {const style = getComputedStyle(span); return {
        text: span.textContent, display: style.display, family: style.fontFamily.replaceAll('"', ''), size: parseFloat(style.fontSize), weight: style.fontWeight,
        italic: style.fontStyle, color: style.color, decoration: style.textDecorationLine, shift: parseFloat(style.verticalAlign),
      };}),
    }))`) as {text: string; height: number; decoration: string; whiteSpace: string; spans: {text: string; display: string; family: string; size: number; weight: string; italic: string; color: string; decoration: string; shift: number}[]}[];
    expect(result).toHaveLength(4); expect(result.map(cell => cell.text)).toEqual(["Bold Large9", wrapped, midWord, midWord]);
    expect(result[0].spans).toHaveLength(3);
    // Partial XLSX run fonts complete against workbook font 0 (Calibri 11), as in the row-height smoke.
    expect(result[0].spans.map(span => [span.text, span.family, span.weight, span.italic, span.decoration])).toEqual([
      ["Bold ", "Calibri", "700", "normal", "none"], ["Large", "Calibri", "400", "italic", "underline"], ["9", "Calibri", "400", "normal", "none"],
    ]);
    expect(result[0].spans[0].size).toBeCloseTo(11, 4); expect(result[0].spans[1].size).toBeCloseTo(20, 4);
    expect(result[0].spans[1].color).toBe("rgb(255, 0, 0)");
    expect(result[0].spans[2].size).toBeCloseTo(7.333333, 4); expect(result[0].spans[2].shift).toBeCloseTo(3.666667, 4);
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
