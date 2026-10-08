import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, createWorkbookDataValidationEditor} from "../runtime";
const id = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
async function menu(session: ReturnType<typeof create>) {
  const result = await session.prepareContextMenu(id, {kind: "selection"});
  if (result.status !== "ready") throw Error("Expected menu");
  return result.readModel.sections.flatMap(section => section.items);
}
it.each(["row", "column"] as const)("derives %s structural and clipboard menu availability from current state", async axis => {
  const session = create();
  try {
    await session.selectHeader(id, {kind: axis, index: 2});
    const initial = await menu(session);
    for (const operation of ["insertBefore", "insertAfter", "delete", "hide"]) expect(initial.find(item => item.id === `${axis}.${operation}`)).toMatchObject({enabled: true});
    expect(initial.find(item => item.id === `${axis}.show`)).toMatchObject({enabled: false});
    for (const clipboard of ["copy", "cut", "paste"]) expect(initial.find(item => item.id === clipboard)).toMatchObject({enabled: true, clipboard, command: null});
    const modes = axis === "row" ? ["values", "formula", "formats", "validation"] : ["values", "formula", "formats", "validation", "column-width"];
    expect(initial.filter(item => item.id.startsWith("pasteSpecial.") && item.command).map(item => item.id)).toEqual(modes.map(mode => `pasteSpecial.${mode}`));
    for (const mode of modes) expect(initial.find(item => item.id === `pasteSpecial.${mode}`)?.enabled).toBe(false);
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis, writes: [{index: 1, hidden: true}]});
    expect((await menu(session)).find(item => item.id === `${axis}.show`)).toMatchObject({enabled: true});
    session.copySelection();
    const copied = await menu(session);
    for (const mode of modes) expect(copied.find(item => item.id === `pasteSpecial.${mode}`)).toMatchObject({enabled: true, command: {kind: "session.pasteSpecial", options: {mode}}});
    expect(copied.some(item => item.id.startsWith("insertCopied."))).toBe(true);
    expect(initial.find(item => item.id === `${axis}.show`)?.enabled).toBe(false);
  } finally {session.dispose();}
});
it("executes menu clear and hide descriptors after host clipboard routing", async () => {
  const session = create();
  try {
    await session.pasteText("Alpha");
    expect((await menu(session)).find(item => item.id === "copy")?.clipboard).toBe("copy");
    session.copySelection(); expect(session.snapshot().clipboard?.mode).toBe("copy");
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    session.goTo("B1");
    expect((await menu(session)).find(item => item.id === "paste")?.clipboard).toBe("paste");
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 1})?.input).toBe("Alpha");
    // The capture remains reusable after its paste overlay is dismissed.
    expect(session.snapshot().clipboard?.mode).toBe("copy");
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    session.copySelection();
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    const clear = (await menu(session)).find(item => item.id === "clear.content")!;
    expect((await session.execute(clear.command!)).status).toBe("committed");
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 1})?.input ?? "").toBe("");
    await session.selectHeader(id, {kind: "row", index: 2});
    const hide = (await menu(session)).find(item => item.id === "row.hide")!;
    expect((await session.execute(hide.command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({2: true});
  } finally {session.dispose();}
});
it("rejects context-menu clear atomically when validation disallows blank", async () => {
  const session = create();
  try {
    await session.pasteText("North");
    await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", values: ["North"], allowBlank: false});
    session.copySelection();
    const clear = (await menu(session)).find(item => item.id === "clear.content")!;
    const before = session.snapshot();
    expect(await session.execute(clear.command!)).toMatchObject({status: "rejected", code: "dataValidation"});
    const after = session.snapshot();
    expect(after.workbook).toBe(before.workbook); expect(after.history).toEqual(before.history);
    expect(after.selection).toEqual(before.selection); expect(after.clipboardOverlayVisible).toBe(true);
    expect(after.workbook.cell(id, {row: 0, col: 0})?.input).toBe("North");
    expect(after.validationFeedback).toMatchObject({kind: "error", issue: {row: 0, col: 0}});
  } finally {session.dispose();}
});
it.each(["header","body"] as const)("prepares %s targets and commits pending text before moving selection",async kind=>{
 const session=create();try{
  const before=session.snapshot();
  expect(await session.prepareContextMenu(id,kind==="header"?{kind:"column",index:2}:{kind:"cell",row:2,col:3})).toMatchObject({status:"ready"});
  const cell=kind==="header"?{row:0,col:2}:{row:2,col:3};
  expect(session.snapshot().selection.activeCell).toEqual(cell);
  expect(session.snapshot().selection.ranges).toEqual(kind==="header"?[{start:{row:0,col:2},end:{row:19,col:2}}]:[{start:cell,end:cell}]);
  const selected=session.snapshot().selection;
  expect(await session.prepareContextMenu(id,kind==="header"?{kind:"column",index:2}:{kind:"cell",...cell})).toMatchObject({status:"ready"});
  expect(session.snapshot().selection).toEqual(selected);
  expect(session.snapshot().workbook).toBe(before.workbook);expect(session.snapshot().history).toEqual(before.history);
  session.beginEdit("draft");
  expect(await session.prepareContextMenu(id,kind==="header"?{kind:"row",index:3}:{kind:"cell",row:4,col:5})).toMatchObject({status:"ready"});
  expect(session.snapshot().editing).toBeNull();expect(session.snapshot().workbook.cell(id,cell)?.value).toBe("draft");
  expect(session.snapshot().selection.activeCell).toEqual(kind==="header"?{row:3,col:0}:{row:4,col:5});
  const committed=session.snapshot();expect(committed.history.undoDepth).toBe(before.history.undoDepth+1);
  await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo();expect(session.snapshot().workbook.document()).toEqual(committed.workbook.document());
 }finally{session.dispose();}
});
