import {expect} from "bun:test";
import {mkdir} from "node:fs/promises";
import {resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";
import {readActiveLibraryBytes} from "./workbook-library-storage";

const filterMessage = "Worksheet filter moves require source and destination wholly inside the same filter body; headers, totals, boundary crossings and cross-sheet moves are unsupported.";
const formulaMessage = "Cannot safely update a formula range that partially intersects this move or has unproven geometry. Partial references support only non-overlapping same-sheet edge strips whose destination stays inside the remaining reference; other partial, overlapping or unproven ranges are unsupported.";

/** Only native pointer/keyboard input authors state; evaluate observes DOM and saved bytes. */
export async function exerciseMoveRecovery(view: Bun.WebView, origin: string) {
  const ui = await nativeWorkbookBrowser(view, origin);
  const output = resolve(import.meta.dir, "../../../../.tmp/usability");
  await mkdir(output, {recursive: true});
  const screenshot = async (phase: string) => Bun.write(resolve(output, `move-fixed-${phase}.png`), await view.screenshot({format: "png"}));
  const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
  const {root} = await view.cdp("DOM.getDocument");
  const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
  await view.cdp("DOM.setFileInputFiles", {nodeId, files: [resolve(import.meta.dir,
    "../../../../docs/fixtures/practical-workflows/operations.xlsx")]});
  await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
  const imported = await ui.document();
  expect(imported.sheetOrder).toHaveLength(5);
  const orders = Object.values(imported.sheets).filter(sheet => sheet.name === "Orders");
  expect(orders).toHaveLength(1);
  const sheetId = orders[0].id;
  const activate = () => view.click(`[role="tab"][data-sheet-id="${sheetId}"]`);
  await activate();
  const chord = async (key: string, command: string) => {
    const event = {key, code: `Key${key.toUpperCase()}`, modifiers: 4, windowsVirtualKeyCode: key.toUpperCase().charCodeAt(0)};
    await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", ...event, commands: [command]});
    await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", ...event});
  };
  const history = () => view.evaluate(`['Undo', 'Redo'].map(label => document.querySelector(
    '[data-testid="workbook-command-toolbar"] button[aria-label="' + label + '"]').disabled)`);
  const restore = async (redo = false) => {
    await view.click(`[data-testid="workbook-command-toolbar"] button[aria-label="${redo ? "Redo" : "Undo"}"]`);
    await ui.saved();
  };
  const editHeader = async (text: string) => {
    await ui.goTo("A1"); await view.click(ui.formula); await chord("a", "SelectAll");
    await view.type(text); await view.press("Enter"); await ui.saved();
  };
  expect(orders[0].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content)
    .toMatchObject({kind: "literal", value: "ID"});
  const result = (document: Awaited<ReturnType<typeof ui.document>>, row: number, col: number) =>
    document.results.cells[sheetId].find(cell => cell.row === row && cell.col === col)?.data.value;
  expect(result(imported, 1, 7)).toEqual({kind: "number", value: 10.2});
  expect(result(imported, 1, 11)).toMatchObject({kind: "number"});
  expect((result(imported, 1, 11) as {value: number}).value).toBeCloseTo(3850.53, 8);

  for (const [phase, message] of [["filter", filterMessage], ["partial-formula", formulaMessage]] as const) {
    // Two real edits and an undo make both history directions available before rejection.
    await editHeader("move recovery history"); await editHeader("ID");
    const redoDocument = await ui.document();
    await restore();
    expect(await history()).toEqual([false, false]);
    const before = await ui.document(), bytes = await view.evaluate(readActiveLibraryBytes);
    expect(Object.keys(before.sheets[sheetId].filters ?? {})).toHaveLength(1);
    await ui.goTo(phase === "filter" ? "F2:H2" : "F3:H3"); await chord("x", "Cut"); await ui.goTo(phase === "filter" ? "F1" : "F5"); await chord("v", "Paste");
    // The banner's message text only: the imported workbook's compatibility warnings stay queued behind the error
    // ("+1 more" control) until dismissed.
    await ui.wait(`Array.from(document.querySelectorAll('[role="alert"] [data-testid="workbook-message-text"]')).filter(node =>
      node.getBoundingClientRect().width > 0).map(node => node.textContent)`, [message]);
    await ui.wait(`document.querySelector('[data-testid="workbook-message-area-queued"]')?.textContent`, "+1 more");
    expect(await ui.document()).toEqual(before);
    expect(await view.evaluate(readActiveLibraryBytes)).toEqual(bytes);
    expect(await history()).toEqual([false, false]);
    await screenshot(phase);
    await restore(true); expect(await ui.document()).toEqual(redoDocument);
    await restore(); expect(await ui.document()).toEqual(before);
    await restore(true); expect(await ui.document()).toEqual(redoDocument);

  }
  const before = await ui.document();
  await ui.goTo("F2:H2"); await chord("x", "Cut"); await ui.goTo("F4"); await chord("v", "Paste");
  await ui.value("=LET(g,C2*D2,g*(1-E2))"); await ui.saved();
  const moved = await ui.document();
  expect(moved.sheets[sheetId].cells.filter(cell => cell.row === 1 && cell.col >= 5 && cell.col <= 7)).toHaveLength(0);
  expect(moved.sheets[sheetId].cells.filter(cell => cell.row === 3 && cell.col >= 5 && cell.col <= 7)).toHaveLength(3);
  expect(result(moved, 3, 7)).toEqual({kind: "number", value: 10.2});
  expect(result(moved, 1, 11)).toMatchObject({kind: "number"});
  expect((result(moved, 1, 11) as {value: number}).value).toBeCloseTo(3814.89, 8);
  expect(moved.sheets[sheetId].filters).toEqual(before.sheets[sheetId].filters);
  expect(await history()).toEqual([false, true]);
  await screenshot("supported-partial");
  await restore(); expect(await ui.document()).toEqual(before);
  expect(await history()).toEqual([false, false]);
  await restore(true); expect(await ui.document()).toEqual(moved);
  await view.reload(); await ui.saved(); await activate();
  expect(await ui.document()).toEqual(moved);
  await ui.goTo("H4"); await ui.value("=F4+G4");
}
