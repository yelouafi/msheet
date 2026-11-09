import {afterEach, beforeEach, expect, it, vi} from "vitest";
vi.mock("@msheet/session", () => {throw Error("Pointer routing must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "../index";

let session: ReturnType<typeof createWorkbookSession>, controller: WorkbookInteractionController;
const sheetId = "sheet-1";
beforeEach(() => {
  session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  controller = new WorkbookInteractionController(session, error => {throw error;});
});
afterEach(() => {controller.dispose(); session.dispose();});
it("resolves modified hyperlinks synchronously without changing selection or workbook", async () => {
  await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 2, hyperlink: {kind: "external", target: "https://example.com/docs"}}]});
  const before = session.snapshot(), cell = {row: 2, col: 2};
  expect(controller.handleHyperlinkPointer(sheetId, cell, false)).toBeNull();
  expect(controller.handleHyperlinkPointer(sheetId, cell, true, true)).toBeNull();
  expect(controller.handleHyperlinkPointer("missing", cell, true)).toBeNull();
  expect(controller.handleHyperlinkPointer(sheetId, cell, true)).toEqual({ok: true, kind: "external", url: "https://example.com/docs"});
  expect(session.snapshot()).toBe(before);
  await controller.dispatch({kind: "beginEdit", input: "="});
  expect(controller.handleHyperlinkPointer(sheetId, cell, true)).toBeNull();
  session.cancelEdit(); controller.startFormatPainting();
  expect(controller.handleHyperlinkPointer(sheetId, cell, true)).toBeNull();
});
it("owns internal hyperlink navigation and consumes unsafe links without starting a drag", async () => {
  const cell = {row: 2, col: 2};
  await session.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "range", sheetId,
    range: {start: {row: 7, col: 3}, end: {row: 8, col: 4}}}}]});
  await controller.beginCellPointer(1, sheetId, {row: 0, col: 0});
  const before = session.snapshot();
  expect(controller.handleHyperlinkPointer(sheetId, cell, true)).toMatchObject({ok: true, kind: "internal"});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 7, col: 3}, ranges: [{start: {row: 7, col: 3}, end: {row: 8, col: 4}}]});
  expect(controller.getState().cellSelectionPointerId).toBeNull();
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  await session.execute({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "external", target: "javascript:alert(1)"}}]});
  expect(controller.handleHyperlinkPointer(sheetId, cell, true)).toEqual({ok: false, code: "unsafeProtocol"});
});

it("activates cross-sheet ranges and explicitly scoped names through current interaction", async () => {
  await session.createSheet("Targets"); const other = session.snapshot().activeSheetId;
  await session.execute({kind: "name.setRange", name: "Foreign", sheetId: other, start: {row: 1, col: 1}, scope: {kind: "worksheet", sheetId: other}});
  await session.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 1, col: 2}});
  await session.execute({kind: "name.setRange", name: "Place", sheetId, start: {row: 3, col: 4}, scope: {kind: "worksheet", sheetId}});
  const cases = [
    {link: {kind: "range", sheetId: other, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}, target: other, start: {row: 0, col: 0}, end: {row: 0, col: 0}},
    {link: {kind: "range", sheetId: other, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}}, target: other, start: {row: 1, col: 1}, end: {row: 2, col: 2}},
    {link: {kind: "namedRange", name: "Foreign", scope: {kind: "worksheet", sheetId: other}}, target: other, start: {row: 1, col: 1}, end: {row: 1, col: 1}},
    {link: {kind: "namedRange", name: "Place", scope: {kind: "workbook"}}, target: sheetId, start: {row: 1, col: 2}, end: {row: 1, col: 2}},
  ] as const;
  for (const {link, target, start, end} of cases) {
    session.activateSheet(sheetId);
    await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: link}]});
    const before = session.snapshot();
    expect(controller.handleHyperlinkPointer(sheetId, {row: 0, col: 0}, true)).toMatchObject({ok: true, kind: "internal"});
    expect(session.snapshot().activeSheetId).toBe(target);
    expect(session.snapshot().selection).toEqual({activeCell: start, ranges: [{start, end}]});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  }
});

it("routes formula destinations through the same modified-pointer boundary",async()=>{
  const {FORMULA_FUNCTION_PACKS}=await import("@msheet/formula-packs-full-preset");
  controller.dispose();session.dispose();
  session=createWorkbookSession({rows:20,cols:10,formulaFunctionPacks:FORMULA_FUNCTION_PACKS},error=>{throw error;});
  controller=new WorkbookInteractionController(session,error=>{throw error;});
  const cell={row:0,col:1};
  expect((await session.execute({kind:'cells.write',sheetId,writes:[{row:0,col:0,input:'https://example.test/one'},{...cell,input:'=HYPERLINK(A1,"Same")'}]})).status).toBe('committed');
  expect(controller.handleHyperlinkPointer(sheetId,cell,true)).toEqual({ok:true,kind:'external',url:'https://example.test/one'});
  expect((await session.execute({kind:'cells.write',sheetId,writes:[{row:0,col:0,input:'https://example.test/two'}]})).status).toBe('committed');
  expect(controller.handleHyperlinkPointer(sheetId,cell,true)).toEqual({ok:true,kind:'external',url:'https://example.test/two'});
  expect((await session.execute({kind:'cells.write',sheetId,writes:[{...cell,input:'=HYPERLINK("#D6","Go")'}]})).status).toBe('committed');
  expect(controller.handleHyperlinkPointer(sheetId,cell,true)).toMatchObject({ok:true,kind:'internal'});
  expect(session.snapshot().selection.activeCell).toEqual({row:5,col:3});
});

it("follows an imported full-column range hyperlink with clipped whole selection", async () => {
  expect(await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "range", sheetId,
    range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}}}]})).toMatchObject({status: "committed"});
  const before = session.snapshot();
  expect(() => controller.handleHyperlinkPointer(sheetId, {row: 0, col: 0}, true)).not.toThrow();
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [
    {start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"},
  ]});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual(before.history);
});
