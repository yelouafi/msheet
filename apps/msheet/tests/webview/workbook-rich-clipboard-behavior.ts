import {expect} from "bun:test";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";
import {cellMenu, openContextItem} from "./workbook-context-menu-behavior";
import {currentWorkbookId, settleOpenedWorkbook, type WorkbookReopenChoice} from "./workbook-test-controls";

type Browser = Awaited<ReturnType<typeof openWorkbookBrowser>>;
const thread = {persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}],
  comments: [{id: "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa", personId: "11111111-1111-4111-8111-111111111111", createdAt: "2026-08-21T10:00:00.000Z", text: "Preserve the cell bundle"}]};
const metadata = {hyperlink: {kind: "external" as const, target: "https://example.test/range-mutation", tooltip: "Range mutation"},
  note: {author: "Ada", text: "Keep this note"}, commentThread: thread};
const source = {input: "=B1+1", value: 5, format: {bgColor: "#fef3c7", bold: true}, ...metadata};
const plain = (input: string) => ({input, value: input, format: null, hyperlink: null, note: null, commentThread: null});

/** `reopen` answers File > Open when this view already holds an earlier fixture (they share the file name). */
async function fixture(view: Bun.WebView, origin: string, mode: "copyMove" | "insertCut" | "insertCopy" | "rejectCopy" | "deleteUp" | "deleteLeft" | "guardDelete", protectedLane = false, reopen?: WorkbookReopenChoice) {
  const ui = await openWorkbookBrowser(view, origin), sheetId = "sheet-1", name = `Rich clipboard ${mode}`;
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, error => {throw error;}); let bytes: Uint8Array;
  try {
    const commands: WorkbookCommand[] = [
      {kind: "workbook.setSettings", settings: {workbookName: name}},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=B1+1"}, {row: 0, col: 1, input: "4"},
        {row: 1, col: 2, input: mode === "copyMove" ? "old target" : mode === "insertCopy" ? "first lane" : "lane"},
        ...(mode === "copyMove" ? [{row: 1, col: 3, input: "9"}] : mode === "insertCopy" ? [
          {row: 2, col: 2, input: "first tail"}, {row: 1, col: 3, input: "9"},
          {row: 1, col: 4, input: "second lane"}, {row: 2, col: 4, input: "second tail"}, {row: 1, col: 5, input: "14"},
        ] : [{row: 2, col: 2, input: "tail"}])]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: source.format}]},
      {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, ...metadata}, ...(mode === "copyMove" ? [{row: 1, col: 2, note: {author: "Lin", text: "Replace this note"}}] : [])]},
    ];
    if (mode === "deleteUp" || mode === "deleteLeft") {
      const rich = mode === "deleteUp" ? {row: 4, col: 3} : {row: 3, col: 4};
      commands.splice(1, 3,
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "clipboard sentinel"}, {row: 0, col: 1, input: "4"}, {row: 3, col: 3, input: "delete"}, {...rich, input: source.input}]},
        {kind: "cells.format", sheetId, writes: [{...rich, format: source.format}]},
        {kind: "cells.annotate", sheetId, writes: [{...rich, ...metadata}]});
    }
    if (mode === "guardDelete") commands.push({kind: "cells.merge", sheetId, range: {start: {row: 5, col: 2}, end: {row: 7, col: 3}}, mode: "all", coveredContent: "reject"});
    if (mode === "rejectCopy") commands.push({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 2}, end: {row: 1, col: 3}}, mode: "all", coveredContent: "reject"});
    if (protectedLane) commands.push({kind: "sheet.protect", sheetId, definition: {
      permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
      editableRanges: [{name: "Editable lane", ranges: [{start: {row: 3, col: 3}, end: mode === "deleteUp" ? {row: 99, col: 3} : {row: 3, col: 25}}], access: {kind: "open"}}],
    }});
    for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  const previous = await currentWorkbookId(view);
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Rich clipboard.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await settleOpenedWorkbook(view, previous, {reopen});
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, name); await ui.saved(); return ui;
}
async function project(ui: Browser, row: number, col: number) {
  const cell = await ui.cell(row, col); if (!cell) return null;
  return {input: cell.input, value: typeof cell.value === "object" && cell.value?.kind === "number" ? cell.value.value : cell.value,
    format: cell.format ?? null, hyperlink: cell.hyperlink ?? null, note: cell.note ?? null, commentThread: cell.commentThread ?? null};
}
async function command(view: Bun.WebView, ui: Browser, reference: string, row: number, col: number, id: string) {
  await ui.goTo(reference); await cellMenu(view, row, col);
  const selector = await openContextItem(view, id);
  await ui.wait(`!!document.querySelector('${selector}:not(:disabled)')`);
  await view.click(selector); await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`); await ui.saved();
}
async function screenshot(view: Bun.WebView, name: string) {
  await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
  await Bun.write(new URL(`../../../../.tmp/${name}.png`, import.meta.url), await view.screenshot({format: "png"}));
}
async function history(view: Bun.WebView, ui: Browser, before: Awaited<ReturnType<Browser["document"]>>, after: Awaited<ReturnType<Browser["document"]>>) {
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); expect(await ui.document()).toEqual(before);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); expect(await ui.document()).toEqual(after);
}
export async function exerciseRichCopyMove(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, "copyMove");
  expect(await project(ui, 0, 0)).toEqual(source); expect(await project(ui, 1, 2)).toEqual({...plain("old target"), note: {author: "Lin", text: "Replace this note"}});
  expect(await project(ui, 2, 4)).toBeNull();
  await command(view, ui, "A1", 0, 0, "copy"); await screenshot(view, "rich-copy-overlay");
  await command(view, ui, "C2", 1, 2, "paste");
  const copied = await project(ui, 1, 2);
  expect(copied).toEqual({...source, input: "=D2+1", value: 10, commentThread: {...thread, comments: [{...thread.comments[0], id: expect.any(String)}]}});
  expect(copied!.commentThread!.comments[0].id).not.toBe(thread.comments[0].id);
  expect(await project(ui, 0, 0)).toEqual(source); const afterCopy = await ui.document();
  await command(view, ui, "C2", 1, 2, "cut"); await screenshot(view, "rich-cut-overlay");
  await command(view, ui, "E3", 2, 4, "paste");
  expect(await project(ui, 0, 0)).toEqual(source); expect(await project(ui, 1, 2)).toBeNull(); expect(await project(ui, 2, 4)).toEqual(copied);
  const afterMove = await ui.document(); await history(view, ui, afterCopy, afterMove);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(afterMove);
}
export async function exerciseRichInsertCut(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, "insertCut"); const before = await ui.document();
  expect(await project(ui, 0, 0)).toEqual(source); expect(await project(ui, 1, 2)).toEqual(plain("lane")); expect(await project(ui, 2, 2)).toEqual(plain("tail"));
  await command(view, ui, "A1", 0, 0, "cut"); await command(view, ui, "C2", 1, 2, "insertCut.down");
  expect(await project(ui, 0, 0)).toBeNull(); expect(await project(ui, 1, 2)).toEqual(source);
  expect(await project(ui, 2, 2)).toEqual(plain("lane")); expect(await project(ui, 3, 2)).toEqual(plain("tail"));
  const after = await ui.document(); await history(view, ui, before, after);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}

export async function exerciseRichInsertCopy(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, "insertCopy"); const before = await ui.document();
  expect(await project(ui, 0, 0)).toEqual(source);
  await command(view, ui, "A1", 0, 0, "copy");
  const ids = [thread.comments[0].id]; let first: Awaited<ReturnType<Browser["document"]>>;
  for (const [reference, col, input, value, lane] of [["C2", 2, "=D2+1", 10, "first"], ["E2", 4, "=F2+1", 15, "second"]] as const) {
    expect(await project(ui, 1, col)).toEqual(plain(`${lane} lane`));
    expect(await project(ui, 2, col)).toEqual(plain(`${lane} tail`));
    await command(view, ui, reference, 1, col, "insertCopied.down");
    const copy = await project(ui, 1, col);
    expect(copy).toEqual({...source, input, value, commentThread: {...thread, comments: [{...thread.comments[0], id: expect.any(String)}]}});
    expect(ids).not.toContain(copy!.commentThread!.comments[0].id); ids.push(copy!.commentThread!.comments[0].id);
    expect(await project(ui, 0, 0)).toEqual(source);
    expect(await project(ui, 2, col)).toEqual(plain(`${lane} lane`)); expect(await project(ui, 3, col)).toEqual(plain(`${lane} tail`));
    if (col === 2) first = await ui.document();
  }
  const after = await ui.document(); await history(view, ui, first!, after);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); expect(await ui.document()).toEqual(first!);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); expect(await ui.document()).toEqual(before);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); expect(await ui.document()).toEqual(first!);
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]'); expect(await ui.document()).toEqual(after);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}

export async function exerciseRejectedRichCopy(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, "rejectCopy"); const before = await ui.document();
  await command(view, ui, "A1", 0, 0, "copy");
  // Right-click the destination directly so the copy outline stays visible.
  await cellMenu(view, 1, 2);
  const selector = '[data-testid="workbook-context-insertCopied.down"]';
  await ui.wait(`!!document.querySelector('${selector}:not(:disabled)')`);
  await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'nearest'})`);
  await view.click(selector);
  await ui.wait(`!!document.querySelector('[data-testid="workbook-context-menu"] [role="alert"]')`);
  expect(await ui.document()).toEqual(before);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]').disabled`)).toBe(true);
  await view.click('[data-testid="active-cell-label"]'); await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);
  await screenshot(view, "rich-rejected-copy-overlay");
  // A rejected insertion must leave the captured rich source available for reuse.
  await command(view, ui, "F2", 1, 5, "insertCopied.down");
  const copy = await project(ui, 1, 5);
  expect(copy).toEqual({...source, input: "=G2+1", value: 1, commentThread: {...thread, comments: [{...thread.comments[0], id: expect.any(String)}]}});
  expect(copy!.commentThread!.comments[0].id).not.toBe(thread.comments[0].id);
  expect(await project(ui, 0, 0)).toEqual(source);
  const after = await ui.document(); await history(view, ui, before, after);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
}

export async function exerciseRichDelete(view: Bun.WebView, origin: string) {
  for (const mode of ["deleteUp", "deleteLeft"] as const) {
    // The second pass opens another Rich clipboard.msheet in the same browser.
    const ui = await fixture(view, origin, mode, false, mode === "deleteLeft" ? "Keep both" : undefined), rich = mode === "deleteUp" ? [4, 3] : [3, 4];
    const before = await ui.document();
    expect(await project(ui, 3, 3)).toEqual(plain("delete")); expect(await project(ui, rich[0], rich[1])).toEqual(source);
    await command(view, ui, "A1", 0, 0, "copy");
    await command(view, ui, "D4", 3, 3, mode === "deleteUp" ? "cellShift.delete.row" : "cellShift.delete.column");
    expect(await project(ui, 3, 3)).toEqual(source); expect(await project(ui, rich[0], rich[1])).toBeNull();
    expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').value`)).toBe("D4");
    const after = await ui.document(); await history(view, ui, before, after);
    await command(view, ui, "J1", 0, 9, "paste"); expect(await project(ui, 0, 9)).toEqual(plain("clipboard sentinel"));
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); expect(await ui.document()).toEqual(after);
    await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(after);
  }
}
export async function exerciseGuardedRichDelete(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, "guardDelete"); const before = await ui.document();
  await command(view, ui, "A1", 0, 0, "copy"); await ui.goTo("D4:E5"); await cellMenu(view, 3, 3);
  const selector = await openContextItem(view, "cellShift.delete.row");
  await ui.wait(`document.querySelector('${selector}')?.disabled`);
  await view.evaluate(`document.querySelector('${selector}').click()`);
  expect(await ui.document()).toEqual(before);
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-menu"]') && !document.querySelector('[data-testid="workbook-context-menu"] [role="alert"]')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]').value`)).toBe("D4:E5");
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]').disabled`)).toBe(true);
  await view.click('[data-testid="active-cell-label"]');
  await command(view, ui, "J1", 0, 9, "paste"); expect(await project(ui, 0, 9)).toMatchObject({...source, input: "=K1+1", value: 1, commentThread: {comments: [{id: expect.any(String)}]}});
  await view.click('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]'); expect(await ui.document()).toEqual(before);
}
export async function exerciseStaleRichCut(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, "insertCut"); const before = await ui.document();
  await command(view, ui, "A1", 0, 0, "cut");
  await ui.goTo("A1"); await view.click(ui.formula); await view.evaluate(`(() => {const input = document.querySelector('${ui.formula}');
    Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, 'newer source'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  await ui.key("Enter"); await ui.saved(); expect(await project(ui, 0, 0)).toMatchObject({input: "newer source"});
  const edited = await ui.document(); await ui.goTo("C2"); await cellMenu(view, 1, 2);
  for (const shift of ["down", "right"]) {
    const selector = `[data-testid="workbook-context-insertCut.${shift}"]`; await ui.wait(`document.querySelector('${selector}')?.disabled`);
    await view.evaluate(`document.querySelector('${selector}').click()`);
  }
  expect(await ui.document()).toEqual(edited); expect(await project(ui, 1, 2)).toEqual(plain("lane"));
  expect(await view.evaluate(`!!document.querySelector('[data-testid="workbook-context-menu"]')`)).toBe(true);
  await view.click('[data-testid="active-cell-label"]'); await history(view, ui, before, edited);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(edited);
}

export async function exerciseProtectedLaneDelete(view: Bun.WebView, origin: string) {
  for (const mode of ["deleteUp", "deleteLeft"] as const) {
    const ui = await fixture(view, origin, mode, true, mode === "deleteLeft" ? "Keep both" : undefined), rich = mode === "deleteUp" ? [4, 3] : [3, 4];
    const before = await ui.document();
    expect(await project(ui, 3, 3)).toEqual(plain("delete"));
    expect(await project(ui, rich[0], rich[1])).toEqual(source);
    await command(view, ui, "D4", 3, 3, mode === "deleteUp" ? "cellShift.delete.row" : "cellShift.delete.column");
    expect(await project(ui, 3, 3)).toEqual(source);
    expect(await project(ui, rich[0], rich[1])).toBeNull();
    const after = await ui.document();
    await history(view, ui, before, after);
    await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`);
    expect(await ui.document()).toEqual(after);
  }
}
