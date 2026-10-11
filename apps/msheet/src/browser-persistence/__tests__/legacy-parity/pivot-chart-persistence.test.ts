import {expect, it, vi} from "vitest";
import type {WorkbookSession, WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
const sourceSheet = "sheet-1", reportSheet = "sheet-2", pivotId = "pivot-1";
async function commit(session: WorkbookSession, command: WorkbookSessionCommand) {
  const outcome = await session.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
}
it("persists the original PivotChart marker and its deletion while retaining an ordinary chart with a missing report", async () => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const open = () => openPersistedWorkbookSession({backend, runtime: {rows: 30, cols: 14}, onError, onState: () => {}});
  const owner = await open();
  try {
    await commit(owner.session, {kind: "sheet.create", name: "Sheet2"});
    await commit(owner.session, {kind: "cells.write", sheetId: sourceSheet, writes: [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const fields = [1, 2, 3].map(n => `pivot-chart-source:field:${n}`);
    await commit(owner.session, {kind: "pivot.create", name: "PivotTable 1", sheetId: reportSheet, anchor: {row: 2, col: 0},
      source: {kind: "range", sheetId: sourceSheet, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [fields[1]], filters: [], measures: [{id: "sales-sum", sourceFieldId: fields[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    for (const [row, pivotChart, name] of [[2, true, "PivotChart 1"], [12, false, "Chart 1"]] as const)
      await commit(owner.session, {kind: "chart.create", definition: {sheetId: reportSheet, name, zIndex: row,
        anchor: {cell: {row, col: 6}, offsetX: 0, offsetY: 0, width: 520, height: 340},
        chart: {type: "column", ...(pivotChart ? {pivotChart: true} : {}), source: {kind: "pivotTableResult", orientation: "columns", pivotTableId: pivotId}}}});
    await owner.flush();
    const original = owner.session.snapshot().workbook.document(), reopened = await open();
    try {
      const session = reopened.session;
      expect(session.snapshot().workbook.document()).toEqual(original);
      expect(session.snapshot().workbook.document().sheetObjects["object-1"]).toMatchObject({chart: {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: pivotId}}});
      await session.clearHistory(); backend.save.mockClear();
      const notify = vi.fn(), stop = session.subscribe(notify);
      await commit(session, {kind: "pivot.delete", pivotIds: [pivotId]}); stop(); await reopened.flush();
      expect(notify).toHaveBeenCalledOnce(); expect(backend.save).toHaveBeenCalledOnce();
      const after = session.snapshot().workbook.document();
      expect(after.sheetObjects["object-1"]).toBeUndefined();
      expect(after.sheetObjects["object-2"]).toMatchObject({chart: {source: {kind: "pivotTableResult", pivotTableId: pivotId}}});
      expect(session.snapshot().workbook.chartData("object-2")).toBeNull(); expect(session.snapshot().history.undoDepth).toBe(1);
      const deleted = await open();
      try {expect(deleted.session.snapshot().workbook.document()).toEqual(after); expect(deleted.session.snapshot().workbook.chartData("object-2")).toBeNull();}
      finally {deleted.dispose(); await deleted.flush();}
      await session.undo(); await reopened.flush(); expect(session.snapshot().workbook.document()).toEqual(original);
      const undone = await open();
      try {expect(undone.session.snapshot().workbook.document()).toEqual(original); expect(undone.session.snapshot().workbook.chartData("object-1")).not.toBeNull();}
      finally {undone.dispose(); await undone.flush();}
      await session.redo(); await reopened.flush(); expect(session.snapshot().workbook.document()).toEqual(after);
      const redone = await open();
      try {expect(redone.session.snapshot().workbook.document()).toEqual(after);}
      finally {redone.dispose(); await redone.flush();}
      expect(onError).not.toHaveBeenCalled();
    } finally {reopened.dispose(); await reopened.flush();}
  } finally {owner.dispose(); await owner.flush();}
});
