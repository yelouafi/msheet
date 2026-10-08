import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
it("projects the original single-cell Pivot window through immutable snapshot reads", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {}), sheetId = "sheet-1", region = "sales-source:field:1", sales = "sales-source:field:2";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 5, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]},
      definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const snapshot = runtime.snapshot(), before = snapshot.document(), query = {start: {row: 6, col: 1}, end: {row: 6, col: 1}};
    const fields = snapshot.pivotEditor("pivot-1")!.retained!.sourceFields, report = snapshot.pivotReports()[0];
    const cells = snapshot.cells(sheetId, query), styles = snapshot.pivotCellStyles(sheetId, query);
    expect(fields).toMatchObject([{id: region, name: "Region"}, {id: sales, name: "Sales"}]);
    expect(report).toMatchObject({id: "pivot-1", anchor: {row: 5, col: 0}, range: {start: {row: 5, col: 0}, end: {row: 8, col: 1}}});
    expect(cells).toHaveLength(1); expect(cells[0]).toMatchObject({row: 6, col: 1, cell: {value: {kind: "number", value: 10}}});
    expect(styles).toHaveLength(1); expect(styles[0]).toMatchObject({row: 6, col: 1, pivotTableStyle: {role: "value"}});
    expect({row: cells[0].row - report.anchor.row, col: cells[0].col - report.anchor.col}).toEqual({row: 1, col: 1});
    // Snapshot outputs reject mutation instead of returning writable clones.
    for (const [target, key, value] of [[fields[0], "name", "Mutated"], [cells[0], "row", 99], [cells[0].cell, "value", "Mutated"], [report.anchor, "row", 99]] as const) {
      expect(Object.isFrozen(target)).toBe(true); expect(Reflect.set(target, key, value)).toBe(false);
    }
    expect(snapshot.pivotEditor("pivot-1")!.retained!.sourceFields).toEqual(fields);
    expect(snapshot.cells(sheetId, query)).toEqual(cells); expect(snapshot.pivotReports()[0]).toEqual(report);
    expect(snapshot.document()).toEqual(before); expect(runtime.snapshot()).toBe(snapshot);
  } finally {runtime.dispose();}
});
