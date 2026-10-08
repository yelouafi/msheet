import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {structuredFormulaCells} from "../features/structured-formula-cells";
import {prepareTableRemovalReferences} from "../prepare-structural-table-references";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import * as cells from "../internal/cell-store";

it("retains valid owner indexes for restored deletion history and rebuilds changed roots", async () => {
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", ownerId = "sheet-2";
  const budget = () => createCalculationBudget(resolveCalculationLimits());
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Removed"}, {row: 2, col: 1, input: "1"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: ownerId, writes: [{row: 0, col: 0, input: "=T[Removed]"}]})).status).toBe("committed");
    const before = runtime.read(), original = runtime.snapshot().document(), root = before.state.document.sheets[ownerId].cells;
    const query = {sheetId, operation: "delete" as const, axis: "row" as const,
      range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}};
    expect((await runtime.checkCellShift(query)).status).toBe("available");
    const index = structuredFormulaCells(root, budget());
    expect(index).toEqual([{row: 0, col: 0}]);
    const table = before.state.document.tables["table-1"];
    const removals = [{sheetId, tableId: table.id, tableName: table.name, range: table.range, columnNames: ["Removed"], entireTable: true}];
    const planned = prepareTableRemovalReferences(before.state.document, removals, budget());
    expect(planned.changes[ownerId]).toHaveLength(1);
    const result = await runtime.execute({kind: "range.shiftCells", ...query});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const deleted = runtime.read();
    expect(structuredFormulaCells(deleted.state.document.sheets[ownerId].cells, budget())).toEqual([]);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.read().state).toBe(before.state);
    expect(runtime.snapshot().document()).toEqual(original);
    const enumerate = vi.spyOn(cells, "storedCells");
    try {
      expect(structuredFormulaCells(runtime.read().state.document.sheets[ownerId].cells, budget())).toBe(index);
      expect(prepareTableRemovalReferences(runtime.read().state.document, removals, budget())).toEqual(planned);
      expect(enumerate).not.toHaveBeenCalled();
    } finally {enumerate.mockRestore();}
    expect((await runtime.execute({kind: "cells.write", sheetId: ownerId, writes: [{row: 1, col: 0, input: "=T[Removed]"}]})).status).toBe("committed");
    expect(structuredFormulaCells(runtime.read().state.document.sheets[ownerId].cells, budget())).toEqual([{row: 0, col: 0}, {row: 1, col: 0}]);
    expect(prepareTableRemovalReferences(runtime.read().state.document, removals, budget()).changes[ownerId]).toHaveLength(2);
    expect(structuredFormulaCells(root, budget())).toBe(index);
    expect(structuredFormulaCells(deleted.state.document.sheets[ownerId].cells, budget())).toEqual([]);
  } finally {runtime.dispose();}
});
