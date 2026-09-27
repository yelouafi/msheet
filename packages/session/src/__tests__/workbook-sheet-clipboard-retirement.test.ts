import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, getWorkbookSheetTabColorReadModel, getWorkbookSheetTabsReadModel, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => sessions.splice(0).forEach(session => session.dispose()));
async function setup() {
  const s = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;}); sessions.push(s);
  await s.pasteText("42"); await s.createSheet("Other"); s.activateSheet("sheet-1"); s.copySelection(); return s;
}
it.each([
  ["create", (s: WorkbookSession) => s.createSheet("Third")],
  ["duplicate", (s: WorkbookSession) => s.duplicateSheet("sheet-1", null)],
  ["move", (s: WorkbookSession) => s.moveSheetBefore("sheet-1", null)],
  ["rename", (s: WorkbookSession) => s.execute({kind: "sheet.rename", sheetId: "sheet-2", name: "Renamed"})],
  ["color", (s: WorkbookSession) => s.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#AbC"})],
  ["hide", (s: WorkbookSession) => s.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"})],
  ["delete", (s: WorkbookSession) => s.execute({kind: "sheet.delete", sheetId: "sheet-2"})],
  ["create descriptor", (s: WorkbookSession) => s.execute({kind: "sheet.create", name: "Third"})],
  ["duplicate descriptor", (s: WorkbookSession) => s.execute({kind: "session.duplicateSheet", sheetId: "sheet-1", beforeSheetId: null})],
  ["move descriptor", (s: WorkbookSession) => s.execute({kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: null})],
  ["reorder descriptor", (s: WorkbookSession) => s.execute({kind: "sheet.reorder", sheetIds: ["sheet-2", "sheet-1"]})],
] as const)("dismisses the captured outline after sheet %s without clearing copied data", async (_name, command) => {
  const s = await setup(), clipboard = s.snapshot().clipboard;
  expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  expect((await command(s)).status).toBe("committed");
  expect(s.snapshot().clipboardOverlayVisible).toBe(false); expect(s.snapshot().clipboard).toBe(clipboard);
});
it("dismisses the copied outline when restoring a hidden sheet", async () => {
  const s = await setup();
  await s.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  s.copySelection(); const clipboard = s.snapshot().clipboard;
  expect((await s.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "visible"})).status).toBe("committed");
  expect(s.snapshot().clipboardOverlayVisible).toBe(false); expect(s.snapshot().clipboard).toBe(clipboard);
});
it("normalizes and clears tab colors with exact one-step history", async () => {
  const s = await setup(), id = "sheet-1";
  const read = () => getWorkbookSheetTabColorReadModel(s.snapshot(), id);
  expect(read()).toEqual({sheetId: id, sheetName: "Sheet1", color: undefined});
  for (const color of ["#AbC", null]) {
    const before = s.snapshot();
    expect((await s.execute({kind: "sheet.setTabColor", sheetId: id, color})).status).toBe("committed");
    const after = s.snapshot(), expected = color ? "#aabbcc" : undefined;
    expect(read()?.color).toBe(expected);
    expect(getWorkbookSheetTabsReadModel(after).sheetTabs[0]).toEqual({id, name: "Sheet1", ...(expected ? {color: expected} : {})});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  }
  expect(getWorkbookSheetTabColorReadModel(s.snapshot(), "missing")).toBeNull();
});
it("preserves clipboard and history on rejected and unchanged sheet commands", async () => {
  const s = await setup(), before = s.snapshot();
  for (const color of ["invalid", 42]) {
    expect((await s.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: color as string})).status).toBe("rejected");
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  }
  expect((await s.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: null})).status).toBe("unchanged");
  expect(s.snapshot().history).toEqual(before.history); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
});
it("preserves a newer clipboard while a sheet command is queued", async () => {
  const s = await setup(), pending = s.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#abc"});
  s.copySelection(); const clipboard = s.snapshot().clipboard;
  expect((await pending).status).toBe("committed");
  expect(s.snapshot().clipboard).toBe(clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
});
it("publishes outline dismissal with the change and preserves a subscriber's newer copy", async () => {
  const s = await setup(); let copied = false; const outlines: boolean[] = [];
  const unsubscribe = s.subscribe(snapshot => {
    if (!copied && snapshot.workbook.sheet("sheet-1").tabColor) {
      copied = true; outlines.push(snapshot.clipboardOverlayVisible); s.copySelection();
    }
  });
  try {
    expect((await s.execute({kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#abc"})).status).toBe("committed");
    expect(outlines).toEqual([false]); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {unsubscribe();}
});
