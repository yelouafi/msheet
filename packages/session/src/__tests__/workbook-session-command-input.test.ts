import {expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookSessionCommand} from "../workbook-session";

it("rejects hostile command graphs before routing workbook or immediate session commands", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, () => {}), getter = vi.fn(() => {throw Error("getter ran");});
  const write = {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]} as const;
  const revoked = Proxy.revocable(write, {}); revoked.revoke();
  const cycle: {kind: string; value?: unknown} = {kind: "session.openPivotChartReport"}; cycle.value = cycle;
  const inputs = [null, undefined, 1, "cells.write", [], {}, revoked.proxy, cycle,
    new Proxy(write, {ownKeys() {throw Error("keys failed");}}),
    Object.defineProperty({}, "kind", {get: getter}),
    Object.defineProperty({kind: "session.openPivotChartReport"}, "expectedRevision", {get: getter}),
    {...write, writes: [Object.defineProperty({row: 0, col: 0}, "input", {get: getter})]}];
  try {
    const before = session.snapshot(), listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      for (const input of inputs) {
        expect(await session.execute(input as WorkbookSessionCommand)).toMatchObject({status: "rejected", code: "invalidCommand"});
        expect(session.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
      }
      expect(getter).not.toHaveBeenCalled();
      expect((await session.execute(write)).status).toBe("committed");
      expect(session.snapshot().workbook.cellEditorInput("sheet-1", {row: 0, col: 0})).toBe("1");
      expect(session.snapshot().history.undoDepth).toBe(1);
      expect((await session.undo())?.status).toBe("committed");
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    } finally {unsubscribe();}
  } finally {session.dispose();}
});
