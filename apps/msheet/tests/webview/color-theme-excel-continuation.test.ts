import {test, expect} from "bun:test";
import {resolve} from "node:path";
import {mkdir} from "node:fs/promises";
import {nativeWorkbookBrowser} from "./native-browser";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";

// Actual production export opened without repair, palette changed and saved in
// Excel 16.114. See the fixture README for provenance; never regenerate it.
const root = resolve(import.meta.dir, "../../../..");
const source = resolve(root, "packages/workbook-xlsx/test-data/color-themes/excel-palette-resaved.xlsx");
const half = 0.499984740745262;
function authored(doc: any, id: string, row: number, col: number) {
  return doc.sheets[id].cells.find((cell: any) => cell.row === row && cell.col === col)?.data;
}
function value(doc: any, id: string, row: number, col: number) {
  return doc.results.cells[id]?.find((cell: any) => cell.row === row && cell.col === col)?.data.value;
}
function rawControls(doc: any) {
  expect(doc.sheetOrder).toHaveLength(2);
  for (const id of doc.sheetOrder) {
    for (const [row, field] of [[2, "textColor"], [4, "bgColor"]] as const) {
      expect([0, 1, 2, 3].map(col => authored(doc, id, row, col).format?.[field])).toEqual([
        {kind: "theme", slot: "dk1"}, "#404040", {kind: "theme", slot: "dk1", tint: half}, "#9f9f9f",
      ]);
    }
    expect([0, 1, 2, 3].map(col => doc.sheets[id].borderEdges[`h:6:${col}`].end.style.color)).toEqual([
      {kind: "theme", slot: "dk1"}, "#404040", {kind: "theme", slot: "dk1", tint: half}, "#9f9f9f",
    ]);
    expect([5, 6].map(col => authored(doc, id, 8, col).content.value)).toEqual([{kind: "number", value: 10}, {kind: "number", value: 20}]);
    expect(authored(doc, id, 8, 7).content).toEqual({kind: "formula", formula: "=F9+G9"});
    expect(value(doc, id, 8, 7)).toEqual({kind: "number", value: 30});
  }
  const id = doc.sheetOrder[0];
  expect([5, 6].map(col => authored(doc, id, 2, col).format.textColor)).toEqual([{kind: "theme", slot: "dk1"}, "#205080"]);
  expect([5, 6].map(col => authored(doc, id, 4, col).format.bgColor)).toEqual([{kind: "theme", slot: "dk1", tint: half}, "#72a7dc"]);
  const linked = [["h:6:5", "end"], ["h:7:5", "start"], ["v:5:6", "end"], ["v:6:6", "start"]] as const;
  const rgb = [["h:6:6", "end"], ["h:7:6", "start"], ["v:6:6", "end"], ["v:7:6", "start"]] as const;
  expect(linked).toHaveLength(4); expect(rgb).toHaveLength(4);
  for (const [key, owner] of linked) expect(doc.sheets[id].borderEdges[key][owner].style.color).toEqual({kind: "theme", slot: "dk1", tint: half});
  for (const [key, owner] of rgb) expect(doc.sheets[id].borderEdges[key][owner].style.color).toBe("#72a7dc");
  expect(Object.keys(doc.tables)).toHaveLength(1);
  expect(doc.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
}

// Run explicitly against the compiled production app. Input is native/CDP;
// evaluate only observes DOM, canvas and the persisted native document.
for (const width of [1280, 900]) test(`actual Excel palette/save/reimport continuation ${width}`, async () => {
  const server = await startCompiledWorkbookServer();
  const output = resolve(root, `.tmp/color-theme/browser/excel-continuation-${width}`);
  await mkdir(output, {recursive: true});
  await using view = new Bun.WebView({width, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  try {
    const ui = await nativeWorkbookBrowser(view, server.origin);
    const input = async (selector: string, text: string) => {
      await view.click(selector);
      await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "a", code: "KeyA", modifiers: 4, commands: ["SelectAll"]});
      await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "a", code: "KeyA", modifiers: 4});
      await view.type(text);
    };
    const {root: dom} = await view.cdp("DOM.getDocument");
    const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: dom.nodeId, selector: '[data-testid="workbook-open-file"]'});
    const old = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
    await view.cdp("DOM.setFileInputFiles", {nodeId, files: [source]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId!==${JSON.stringify(old)}`);
    await ui.saved();
    const before = await ui.document();
    rawControls(before);
    expect(before.colorTheme.colors).toEqual({
      lt1: "#ffffff", dk1: "#000000", lt2: "#e7e6e6", dk2: "#44546a",
      accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000",
      accent5: "#5b9bd5", accent6: "#70ad47", hlink: "#0563c1", folHlink: "#954f72",
    });
    expect(value(before, before.sheetOrder[0], 9, 7)).toEqual({kind: "number", value: 33});
    await Bun.write(resolve(output, "excel-reimport-before.png"), await view.screenshot({format: "png"}));
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
    await input('[data-testid="command-finder-input"]', "Workbook color themes");
    await ui.wait(`!!document.querySelector('[role="option"][data-command-id="workbook-color-themes"]:not(:disabled)')`);
    await view.press("Enter");
    await ui.wait(`!!document.querySelector('[role="dialog"] input[type="text"]')`);
    const point = await view.evaluate(`(() => {const r=document.querySelectorAll('[role="dialog"] input[type="text"]')[1].getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2};})()`);
    await view.click(point.x, point.y);
    await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "a", code: "KeyA", modifiers: 4, commands: ["SelectAll"]});
    await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "a", code: "KeyA", modifiers: 4});
    await view.type("#808080");
    await view.click('[role="dialog"] button:last-child');
    await ui.wait(`!document.querySelector('[role="dialog"]')`); await ui.saved();
    const changed = await ui.document();
    rawControls(changed);
    expect(changed.colorTheme.colors.dk1).toBe("#808080");
    expect(changed.sheets).toEqual(before.sheets);
    await view.click('button[aria-label="Undo"]'); await ui.saved();
    expect(await ui.document()).toEqual(before);
    await view.click('button[aria-label="Redo"]'); await ui.saved();
    expect(await ui.document()).toEqual(changed);
    for (const id of before.sheetOrder) {
      await view.click(`[role="tab"][data-sheet-id="${id}"]`); await ui.goTo("A5");
      const counts = await view.evaluate(`(() => {const c=document.querySelector('[data-testid="grid-viewport-canvas"]'),d=c.getContext('2d').getImageData(0,0,c.width,c.height).data;let gray=0,fixed=0;for(let i=0;i<d.length;i+=4){if(d[i]===128&&d[i+1]===128&&d[i+2]===128)gray++;if(d[i]===64&&d[i+1]===64&&d[i+2]===64)fixed++;}return {gray,fixed};})()`);
      expect(counts.gray).toBeGreaterThan(100); expect(counts.fixed).toBeGreaterThan(100);
    }
    await view.click(`[role="tab"][data-sheet-id="${before.sheetOrder[0]}"]`); await ui.goTo("F10");
    await input(ui.formula, "17"); await view.press("Enter"); await ui.saved();
    const after = await ui.document(), id = after.sheetOrder[0];
    rawControls(after);
    expect(authored(after, id, 9, 5).content).toEqual({kind: "literal", input: "17", value: {kind: "number", value: 17}, source: {kind: "number", isPercent: false, fractionDigits: 0}});
    expect(authored(after, id, 9, 7).content).toEqual({kind: "formula", formula: "=F10+G9"});
    expect(value(after, id, 9, 7)).toEqual({kind: "number", value: 37});
    await Bun.write(resolve(output, "excel-reimport-palette-and-edit.png"), await view.screenshot({format: "png"}));
  } catch (error) {
    await Bun.write(resolve(output, "failure.png"), await view.screenshot({format: "png"}));
    throw error;
  } finally { server.server.stop(true); }
}, 60000);
