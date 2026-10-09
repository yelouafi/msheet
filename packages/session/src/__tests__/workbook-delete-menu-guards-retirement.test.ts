import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession} from "../runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const id = "sheet-1";
const restrictions = ["merge", "table", "filter", "spill", "pivotSource", "pivotResult", "protection"] as const;
it.each(restrictions.flatMap(restriction => (["row", "column"] as const).map(axis => ({restriction, axis}))))(
  "disables and atomically rejects $axis menu deletion through a partial $restriction owner", async ({restriction, axis}) => {
    const session = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
    try {
      await session.pasteText("clipboard sentinel"); session.copySelection();
      const partial = axis === "row" ? {start: {row: 5, col: 2}, end: {row: 7, col: 3}} : {start: {row: 2, col: 5}, end: {row: 3, col: 7}};
      let targetSheet = id, range = {start: {row: 3, col: 3}, end: {row: 4, col: 4}};
      if (restriction === "merge") expect((await session.execute({kind: "cells.merge", sheetId: id, range: partial, mode: "all", coveredContent: "reject"})).status).toBe("committed");
      else if (restriction === "spill") {
        expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{...partial.start, input: "={1,2;3,4}"}]})).status).toBe("committed");
        expect(session.snapshot().workbook.cell(id, {row: partial.start.row + 1, col: partial.start.col + 1})?.value).toEqual({kind: "number", value: 4});
      } else if (restriction === "protection") {
        expect((await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}})).status).toBe("committed");
      } else {
        const source = restriction === "pivotResult" ? {start: {row: 0, col: 2}, end: {row: 2, col: 3}} : partial;
        const writes = [];
        for (let row = source.start.row; row <= source.end.row; row++) for (let col = source.start.col; col <= source.end.col; col++) writes.push({row, col, input: row === source.start.row ? `Field${col}` : `${row * 10 + col}`});
        expect((await session.execute({kind: "cells.write", sheetId: id, writes})).status).toBe("committed");
        if (restriction === "table") expect((await session.execute({kind: "table.create", sheetId: id, ...source, hasHeaders: true})).status).toBe("committed");
        else if (restriction === "filter") expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: source, criteria: {}})).status).toBe("committed");
        else {
          await session.execute({kind: "sheet.create", name: "Report"});
          const fieldIds = Array.from({length: source.end.col - source.start.col + 1}, (_, i) => `field${i}`);
          expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 2, col: 2},
            source: {kind: "range", sheetId: id, range: source, fieldIds, refreshPolicy: "manual"},
            definition: {rowFieldIds: [fieldIds[0]], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: fieldIds[1], caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
          if (restriction === "pivotResult") {targetSheet = "sheet-2"; range = {start: {row: 2, col: 2}, end: {row: 2, col: 2}};}
        }
      }
      session.select(targetSheet, {activeCell: range.start, ranges: [range]});
      const result = await session.prepareContextMenu(targetSheet, {kind: "selection"});
      if (result.status !== "ready") throw Error("Expected menu");
      const item = result.readModel.sections.find(section => section.id === "cellShift")!.items.find(item => item.id === `cellShift.delete.${axis}`)!;
      expect(item.enabled).toBe(false);
      const before = session.snapshot(), listener = vi.fn(), unsubscribe = session.subscribe(listener);
      try {
        expect((await session.execute(item.command!)).status).toBe("rejected");
        const after = session.snapshot();
        expect(after.workbook).toBe(before.workbook); expect(after.history).toEqual(before.history);
        expect(after.selection).toEqual(before.selection); expect(after.clipboard).toBe(before.clipboard);
        expect(after.clipboardOverlayVisible).toBe(before.clipboardOverlayVisible);
        expect(listener.mock.calls).toEqual([]);
        // lint-tests-disable vacuous-every: a rejected command publishes nothing; emptiness is pinned by toEqual([]) above, the snapshot check guards any future publication
        expect(listener.mock.calls.every(([snapshot]) => snapshot.workbook === before.workbook)).toBe(true);
      } finally {unsubscribe();}
    } finally {session.dispose();}
  },
);
