import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookRowHeightResolver} from "../workbook-row-height-resolver";

it("yields before candidate scanning and honors cancellation at that boundary", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const snapshot = session.snapshot().workbook, scan = vi.fn(snapshot.nonBlankCells);
    const candidate = {...snapshot, nonBlankCells: scan};
    let resume!: () => void, canceled = false;
    const resolver = createWorkbookRowHeightResolver({measureText: () => {throw Error("No wrapped cells");},
      yieldExecution: () => new Promise<void>(resolve => {resume = resolve;})});
    const request = {before: snapshot, candidate, command: null, structure: [], automaticRows: [], isCanceled: () => canceled};
    const pending = resolver(request);
    expect(scan).not.toHaveBeenCalled();
    resume();
    expect(await pending).toEqual({updates: [], automaticRows: []});
    expect(scan).toHaveBeenCalledTimes(1);
    scan.mockClear();
    const abandoned = resolver(request);
    canceled = true; resume();
    expect(await abandoned).toEqual({updates: [], automaticRows: []});
    expect(scan).not.toHaveBeenCalled();

  } finally {session.dispose();}
});
