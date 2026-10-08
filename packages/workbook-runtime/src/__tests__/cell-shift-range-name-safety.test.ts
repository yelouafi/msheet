import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const options = {rows: 20, cols: 20};

for (const axis of ["row", "column"] as const) {
  const cell = (along: number, across: number) => axis === "row" ? {row: along, col: across} : {row: across, col: along};
  it.each([
    {operation: "insert" as const, first: 17, last: 19, acrossFirst: 4, acrossLast: 4},
    {operation: "insert" as const, first: 17, last: 19, acrossFirst: 3, acrossLast: 5},
    {operation: "delete" as const, first: 4, last: 6, acrossFirst: 3, acrossLast: 5},
  ])(`rejects ${axis} $operation that loses a rectangular name target`, async ({operation, first, last, acrossFirst, acrossLast}) => {
    const runtime = createWorkbookRuntime(options, () => {});
    try {
      expect((await runtime.execute({kind: "name.setRange", name: "SavedArea", sheetId,
        start: cell(first, acrossFirst), end: cell(last, acrossLast)})).status).toBe("committed");
      const before = runtime.snapshot();
      let publications = 0; runtime.subscribe(() => publications++);
      expect(await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation,
        range: {start: cell(4, 4), end: cell(5, 4)}})).toMatchObject({status: "rejected", code: "invalidCellShift"});
      expect(runtime.snapshot()).toBe(before);
      expect(publications).toBe(0);
    } finally {runtime.dispose();}
  });

  it(`retains ${axis} partial insertion coverage when no target overflows`, async () => {
    const runtime = createWorkbookRuntime(options, () => {});
    try {
      expect((await runtime.execute({kind: "name.setRange", name: "SavedArea", sheetId,
        start: cell(4, 3), end: cell(6, 5)})).status).toBe("committed");
      expect((await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation: "insert",
        range: {start: cell(4, 4), end: cell(4, 4)}})).status).toBe("committed");
      expect(runtime.snapshot().namedRanges.SAVEDAREA).toMatchObject({start: cell(4, 3), end: cell(7, 5)});
    } finally {runtime.dispose();}
  });

  it(`preserves ${axis} contained deletion, history and reference-error tombstones`, async () => {
    const runtime = createWorkbookRuntime(options, () => {});
    try {
      await runtime.execute({kind: "name.setRange", name: "SavedArea", sheetId, start: cell(4, 4), end: cell(6, 4)});
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation: "delete",
        range: {start: cell(4, 4), end: cell(5, 4)}});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected safe deletion");
      expect(runtime.snapshot().namedRanges.SAVEDAREA).toMatchObject({start: cell(4, 4), end: cell(4, 4)});
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      expect((await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation: "delete",
        range: {start: cell(4, 4), end: cell(4, 4)}})).status).toBe("committed");
      expect(runtime.snapshot().namedRanges.SAVEDAREA.referenceError).toBe("#REF!");
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {
        expect((await loaded.runtime.execute({kind: "range.shiftCells", sheetId, axis, operation: "insert",
          range: {start: cell(4, 4), end: cell(4, 4)}})).status).toBe("committed");
        expect(loaded.runtime.snapshot().namedRanges.SAVEDAREA.referenceError).toBe("#REF!");
      } finally {loaded.runtime.dispose();}
    } finally {runtime.dispose();}
  });
}
