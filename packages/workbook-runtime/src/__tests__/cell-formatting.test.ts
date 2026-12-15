import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import type { WorkbookCommand } from "../commands";

it("owns formatting patches, preserves content and clears explicit properties with exact history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "50%"}]});
  const before = runtime.read().state;
  const format = {bold: true, textColor: "#F00", displayFormat: " 0.00 "};
  const pending = runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format}]});
  format.bold = false;
  const result = await pending;
  expect(result.status).toBe("committed");
  if (result.status !== "committed") return;
  const after = runtime.read().state;
  const cell = readStoredCell<AuthoredCell>(after.document.sheets["sheet-1"].cells, 0, 0);
  expect(cell).toMatchObject({value: {content: {input: "50%", value: {kind: "number", value: 0.5}}, format: {bold: true, textColor: "#ff0000", displayFormat: " 0.00 "}}});
  if (cell.present) expect(cell.value.format).toEqual({bold: true, textColor: "#ff0000", displayFormat: " 0.00 "});
  expect(after.calculation).toBe(before.calculation);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {bold: null}}]})).toMatchObject({status: "committed"});
  const cleared = readStoredCell<AuthoredCell>(runtime.read().state.document.sheets["sheet-1"].cells, 0, 0);
  if (cleared.present) expect(cleared.value.format).toEqual({textColor: "#ff0000", displayFormat: " 0.00 "});
});

it("creates and removes sparse blank formatting with net-zero patches and bounded grid growth", async () => {
  const runtime = new WorkbookRuntime({rows: 5, cols: 5}, () => {});
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
    {row: 100, col: 100, format: {bold: true}}, {row: 100, col: 100, format: {bold: null}},
  ]})).toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
    {row: 100, col: 100, format: {bold: true}}, {row: 100, col: 100, format: {bold: null}},
    {row: 6, col: 7, format: {italic: true}},
  ]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.sheets["sheet-1"]).toMatchObject({gridRows: 7, gridCols: 8});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 6, col: 7, format: {italic: null}}]});
  expect(readStoredCell(runtime.read().state.document.sheets["sheet-1"].cells, 6, 7).present).toBe(false);
});

it("rejects invalid format fields and budget exhaustion without publishing earlier patches", async () => {
  const runtime = new WorkbookRuntime({calculationLimits: {maxMaterializedCells: 2}}, () => {});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  for (const format of [{bold: "yes"}, {fontSize: Infinity}, {align: "diagonal"}, {dataBar: {}}, {unknown: true}, {textColor: "not-a-color"}]) {
    expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, format: {bold: true}}, {row: 1, col: 0, format},
    ]} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidCellFormat"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [0, 1, 2].map(row => ({row, col: 0, format: {bold: true}}))}))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
});
