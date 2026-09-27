import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Resize contracts must not load the legacy workbook engine");});
vi.mock("@msheet/session", () => {throw Error("Resize contracts must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookHeaderResize} from "../workbook-header-resize";
import {createWorkbookHeaderAutoFitResolver} from "../workbook-header-auto-fit";

it("owns header resize drag preview and publishes it through sheet overlays", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    session.select("sheet-1", {activeCell: {row: 0, col: 1}, ranges: [
      {start: {row: 0, col: 1}, end: {row: 3, col: 1}},
      {start: {row: 0, col: 3}, end: {row: 3, col: 3}},
    ]});
    const before = session.snapshot(), frame = createWorkbookGridFrame(before, {width: 260, height: 160, scrollLeft: 0, scrollTop: 0});
    const resize = createWorkbookHeaderResize(error => {throw error;}), changed = vi.fn();
    const detach = resize.subscribe(changed);
    expect(resize.begin(frame, 7, {x: 250, y: 8})).toBe(true);
    expect(resize.snapshot()).toMatchObject({size: 100, cursor: "col-resize", badge: {text: "100px"}, line: {left: 250, height: 160}});
    resize.move(frame, 7, {x: 270, y: 8});
    expect(resize.snapshot()).toMatchObject({size: 120, badge: {text: "120px"}, line: {left: 260, width: 0}});
    expect(session.snapshot()).toBe(before);
    const command = resize.end(frame, 7)!;
    expect(command).toMatchObject({writes: [{index: 1, size: 120}, {index: 3, size: 120}]});
    expect(resize.snapshot()).toBeNull(); expect(changed).toHaveBeenCalledTimes(3);
    expect(resize.end(frame, 7)).toBeNull();
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({1: 120, 3: 120});
    expect(session.snapshot().history.undoDepth).toBe(1);
    await session.undo(); expect(session.snapshot().workbook.sheet("sheet-1").columnWidths).toEqual({});
    detach();
  } finally {session.dispose();}
});
it("owns header autofit measurement and commits through session", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    await session.pasteText("Long value"); session.clearHistory();
    const measureText = vi.fn(({text}: {text: string}) => ({height: 32, width: text.length * 8 + 12}));
    expect((await session.autoFitHeader("column", 0, createWorkbookHeaderAutoFitResolver({measureText, yieldExecution: async () => {}}))).status).toBe("committed");
    expect(measureText).toHaveBeenCalledWith(expect.objectContaining({text: "Long value"}));
    expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBe(92);
    expect(session.snapshot().history.undoDepth).toBe(1);
    await session.undo(); expect(session.snapshot().workbook.sheet("sheet-1").columnWidths[0]).toBeUndefined();
  } finally {session.dispose();}
});
