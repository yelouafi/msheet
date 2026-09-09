import {expect, it, vi} from "vitest";
import * as language from "@msheet/formula-language";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import * as cells from "../internal/cell-store";
import {structuredFormulaCells} from "../features/structured-formula-cells";
import {prepareTableRemovalReferences} from "../prepare-structural-table-references";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const sheetId = "sheet-1", ownerId = "sheet-2";

it("indexes only structured formula cells and reuses immutable roots across repeated deletion planning", async () => {
  const runtime = new WorkbookRuntime({rows: 240, cols: 12}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row: 1, col: index + 1, input}))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: ownerId, writes: [
      ...Array.from({length: 200}, (_, row) => ({row, col: 0, input: `=${row}+1`})),
      {row: 0, col: 1, input: "=T[Removed]"},
    ]})).status).toBe("committed");
    const table = runtime.snapshot().tables["table-1"];
    const removal = {sheetId, tableId: table.id, tableName: table.name, range: table.range, columnNames: ["Removed"], entireTable: false};
    const before = runtime.read(), root = before.state.document.sheets[ownerId].cells;
    const rewrite = vi.spyOn(language, "invalidateTableColumnRefsInFormula"), enumerate = vi.spyOn(cells, "storedCells");
    try {
      const first = prepareTableRemovalReferences(before.state.document, [removal], budget());
      expect(rewrite).toHaveBeenCalledTimes(1);
      expect(enumerate).toHaveBeenCalledTimes(2);
      expect(first.changes[ownerId]).toHaveLength(1);
      expect(first.changes[ownerId][0]).toMatchObject({row: 0, col: 1});
      const index = structuredFormulaCells(root, budget());
      expect(index).toEqual([{row: 0, col: 1}]);
      expect(Object.isFrozen(index)).toBe(true);
      rewrite.mockClear(); enumerate.mockClear();
      const warm = prepareTableRemovalReferences(before.state.document, [removal], budget());
      expect(rewrite).toHaveBeenCalledTimes(1);
      expect(enumerate).not.toHaveBeenCalled();
      expect(warm).toEqual(first);
      expect(structuredFormulaCells(root, budget())).toBe(index);
      expect(runtime.read()).toBe(before);
      expect((await runtime.execute({kind: "cells.write", sheetId: ownerId, writes: [{row: 1, col: 1, input: "=T[Removed]"}]})).status).toBe("committed");
      rewrite.mockClear(); enumerate.mockClear();
      const next = prepareTableRemovalReferences(runtime.read().state.document, [removal], budget());
      expect(rewrite).toHaveBeenCalledTimes(2);
      expect(enumerate).toHaveBeenCalledTimes(1);
      expect(next.changes[ownerId]).toHaveLength(2);
      expect(structuredFormulaCells(runtime.read().state.document.sheets[ownerId].cells, budget())).toEqual([{row: 0, col: 1}, {row: 1, col: 1}]);
      expect(structuredFormulaCells(root, budget())).toBe(index);
    } finally {rewrite.mockRestore(); enumerate.mockRestore();}
    const original = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, operation: "delete", axis: "column",
      range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    expect(result.status).toBe("committed");
    for (const row of [0, 1]) expect(runtime.snapshot().cellEditorInput(ownerId, {row, col: 1})).toBe("=#REF!");
    for (let row = 0; row < 200; row++) {
      expect(runtime.snapshot().cellEditorInput(ownerId, {row, col: 0})).toBe(`=${row}+1`);
      expect(runtime.snapshot().cell(ownerId, {row, col: 0})?.value).toEqual({kind: "number", value: row + 1});
    }
    const deleted = runtime.snapshot().document();
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(original);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("does not cache incomplete indexes and distinguishes references from quoted bracket text", () => {
  const editor = new cells.CellEditor<import("../model/workbook").AuthoredCell>(null);
  for (const [row, formula] of ['="T[Removed]"', "=T[Removed]", "=[Removed]", "=SUM(1,2)", '="["'].entries())
    editor.set(row, 0, {content: {kind: "formula", formula}});
  const root = editor.finish().cells;
  expect(() => structuredFormulaCells(root, budget({maxCellReads: 2}))).toThrow("Calculation limit");
  const enumerate = vi.spyOn(cells, "storedCells");
  try {
    const index = structuredFormulaCells(root, budget());
    expect(enumerate).toHaveBeenCalledTimes(1);
    expect(index).toEqual([{row: 1, col: 0}, {row: 2, col: 0}]);
    expect(structuredFormulaCells(root, budget())).toBe(index);
    expect(enumerate).toHaveBeenCalledTimes(1);
    expect(structuredFormulaCells(null, budget())).toEqual([]);
  } finally {enumerate.mockRestore();}
});
