import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Preview contracts must use the current renderer");});
vi.mock("@msheet/session", () => {throw Error("Preview contracts must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookTableResize} from "../workbook-table-resize";
import {createWorkbookAutofill} from "../workbook-autofill";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};

it("owns table resize preview and refreshes the renderer model", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    const before = session.snapshot(), initial = createWorkbookGridFrame(before, viewport), drag = createWorkbookTableResize(error => {throw error;});
    let frame = initial, changes = 0;
    const unsubscribe = drag.subscribe(() => {changes++; frame = createWorkbookGridFrame(before, viewport, {}, drag.snapshot());});
    expect(drag.snapshot()).toBeNull();
    expect(drag.begin(initial, 1, {x: 250, y: 72})).toBe(true);
    drag.move(initial, 1, {x: 350, y: 96});
    const preview = drag.snapshot();
    expect(preview).toEqual({tableId: "table-1", bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 2}}});
    expect(frame).not.toBe(initial); expect(frame.frame.overlayCommandGroups).not.toEqual(initial.frame.overlayCommandGroups);
    const count = changes; drag.move(initial, 1, {x: 350, y: 96});
    expect(drag.snapshot()).toBe(preview); expect(changes).toBe(count);
    drag.cancel(); expect(drag.snapshot()).toBeNull(); expect(changes).toBe(count + 1);
    expect(frame.frame.overlayCommandGroups).toEqual(initial.frame.overlayCommandGroups);
    expect(session.snapshot()).toBe(before); unsubscribe();
  } finally {session.dispose();}
});
it("owns fill preview and refreshes the renderer model", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("1");
    const before = session.snapshot(), initial = createWorkbookGridFrame(before, viewport), drag = createWorkbookAutofill(error => {throw error;});
    let frame = initial, changes = 0;
    const unsubscribe = drag.subscribe(() => {changes++; frame = createWorkbookGridFrame(before, viewport, {}, null, drag.snapshot());});
    expect(drag.snapshot()).toBeNull(); expect(drag.begin(initial, 1, {x: 150, y: 48})).toBe(true);
    drag.move(initial, 1, {x: 100, y: 84}); const preview = drag.snapshot();
    expect(preview?.bounds).toEqual({topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 0}});
    expect(frame).not.toBe(initial); expect(frame.frame.overlayCommandGroups).not.toEqual(initial.frame.overlayCommandGroups);
    const count = changes; drag.move(initial, 1, {x: 100, y: 84});
    expect(drag.snapshot()).toBe(preview); expect(changes).toBe(count);
    drag.cancel(); expect(drag.snapshot()).toBeNull(); expect(changes).toBe(count + 1);
    expect(frame.frame.overlayCommandGroups).toEqual(initial.frame.overlayCommandGroups);
    expect(session.snapshot()).toBe(before); unsubscribe();
  } finally {session.dispose();}
});
