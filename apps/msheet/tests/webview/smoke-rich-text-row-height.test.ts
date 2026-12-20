import {expect, test} from "bun:test";
import {mkdir, mkdtemp, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join, resolve} from "node:path";
import {writeXlsx, type XlsxCoreWorksheetRecord} from "@msheet/xlsx";
import {DEFAULT_COL_WIDTH} from "@msheet/core/spreadsheet-defaults";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {importedInsertionBrowser} from "./imported-insertion-browser";

test("paints imported run fonts and colours and persists automatic rich row heights without authored row dimensions", async () => {
  const directory = await mkdtemp(join(tmpdir(), "msheet-rich-height-"));
  const server = await startCompiledWorkbookServer();
  try {
    const wrapped = "wrapped words wrapped words wrapped words", columnText = "Column auto-fit sample";
    const sheet: XlsxCoreWorksheetRecord = {name: "Rich heights", visibility: "visible", showGridlines: true,
      frozenRows: 0, frozenColumns: 0, merges: [], columns: [], rows: [], cells: [
        {row: 0, col: 0, value: {kind: "string", value: "Bold Large9", runs: [
          {text: "Bold ", font: {bold: true}}, {text: "Large", font: {size: 20, color: "#ff0000"}}, {text: "9", font: {vertAlign: "superscript"}},
        ]}},
        {row: 1, col: 0, styleIndex: 1, value: {kind: "string", value: wrapped, runs: [{text: wrapped, font: {size: 18}}]}},
        {row: 2, col: 0, styleIndex: 1, value: {kind: "string", value: wrapped}},
        {row: 3, col: 0, value: {kind: "string", value: "2", runs: [{text: "2", font: {vertAlign: "superscript"}}]}},
        {row: 4, col: 1, value: {kind: "string", value: columnText, runs: [{text: columnText, font: {size: 20}}]}},
        {row: 4, col: 2, value: {kind: "string", value: columnText}},
      ]};
    expect(sheet.rows).toEqual([]); expect(sheet.cells).toHaveLength(6);
    const path = join(directory, "rich-row-heights.xlsx");
    await Bun.write(path, await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
      defaultFont: {family: "Arial", size: 13}, styles: [{font: {family: "Arial", size: 13}}, {font: {family: "Arial", size: 13}, alignment: {wrapText: true}}], sheets: [sheet]}));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    // Partial run rPr completes against workbook font 0 (Calibri 11), per Excel (RT-2 X9).
    const ui = await importedInsertionBrowser(view, server.origin);
    await view.evaluate(`(() => {window.__richHeightPaints = [];
      const original = CanvasRenderingContext2D.prototype.fillText;
      CanvasRenderingContext2D.prototype.fillText = function(text, x, y, ...rest) {
        // Cells paint through an offscreen cache canvas; headers use the UI font, cells their own family.
        window.__richHeightPaints.push({text: String(text), font: this.font, color: this.fillStyle});
        return original.call(this, text, x, y, ...rest);
      };})()`);
    await ui.open(path);
    await ui.wait(`window.__richHeightPaints.some(p => p.text === 'Large')`);
    await ui.wait(`window.__richHeightPaints.some(p => p.text === '9' && /Calibri/.test(p.font))`);
    const paints = await view.evaluate(`["Bold ", "Large", "9"].map(text => window.__richHeightPaints.findLast(p => p.text === text && /Calibri/.test(p.font)))`) as {text: string; font: string; color: string}[];
    expect(paints).toHaveLength(3);
    expect(paints.map(paint => paint.text)).toEqual(["Bold ", "Large", "9"]);
    expect(paints[0].font).toMatch(/^(?:700|bold) 11px Calibri$/);
    expect(paints[1].font).toMatch(/^(?:400 |normal )?20px Calibri$/);
    expect(paints[1].color).toBe("#ff0000");
    expect(paints[2].font).toMatch(/^(?:400 |normal )?7\.333\d*px Calibri$/);
    let saved = await ui.document();
    for (let attempt = 0; saved.sheets[saved.sheetOrder[0]].rowHeights[0] !== 35 && attempt < 100; attempt++) {
      await Bun.sleep(20); saved = await ui.document();
    }
    expect(saved.sheetOrder).toHaveLength(1);
    const model = saved.sheets[saved.sheetOrder[0]];
    expect(model.cells).toHaveLength(6);
    // 20px nominal run -> 31px line box; 24 + 31 - 20 = 35.
    expect(model.rowHeights[0]).toBe(35);
    expect(model.rowHeights[1]).toBeGreaterThan(model.rowHeights[2]);
    expect(model.rowHeights[3]).toBeUndefined();
    // Select each header, then double-click its right resize boundary, as in runtime-release-2.
    for (const col of [1, 2]) {
      const dimensions = saved.sheets[saved.sheetOrder[0]].columnWidths;
      let left = 50;
      for (let index = 0; index < col; index++) left += dimensions[index] ?? DEFAULT_COL_WIDTH;
      const width = dimensions[col] ?? DEFAULT_COL_WIDTH;
      for (const [type, x] of [["pointerdown", left + width / 2], ["pointerup", left + width / 2], ["dblclick", left + width]] as const) {
        await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
          grid.dispatchEvent(new ${type === "dblclick" ? "MouseEvent" : "PointerEvent"}(${JSON.stringify(type)}, {
            bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0,
            buttons: ${type === "pointerdown" ? 1 : 0}, clientX: rect.left + ${x}, clientY: rect.top + 12}));})()`);
      }
      saved = await ui.document();
      for (let attempt = 0; saved.sheets[saved.sheetOrder[0]].columnWidths[col] === undefined && attempt < 100; attempt++) {
        await Bun.sleep(20); saved = await ui.document();
      }
      expect(saved.sheets[saved.sheetOrder[0]].columnWidths[col]).toBeGreaterThan(0);
    }
    const widths = saved.sheets[saved.sheetOrder[0]].columnWidths;
    expect(Object.keys(widths)).toHaveLength(2);
    expect(widths[1]).toBeGreaterThan(widths[2]);
    const output = resolve(import.meta.dir, "../../../../.tmp"); await mkdir(output, {recursive: true});
    await Bun.write(resolve(output, "rich-text-row-height.png"), await view.screenshot({format: "png"}));
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 60000);
