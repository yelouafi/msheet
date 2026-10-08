import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {getWorkbookCellShiftDialogReadModel} from "../workbook-cell-shift-dialog";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 30, cols: 12}, error => {throw error;});
it("owns the original A2:C2 dialog availability, order, labels and defaults after preparation", async () => {
  const s = create();
  try {
    s.goTo("A2:C2"); const before = s.snapshot(); await s.requestCellShiftAvailability();
    for (const mode of ["insert", "delete"] as const) {
      const model = getWorkbookCellShiftDialogReadModel(s.snapshot(), mode);
      expect(model).toMatchObject({mode, enabled: true, rangeLabel: "A2:C2", defaultOptionId: mode === "insert" ? "down" : "up"});
      expect(model.options.map(option => option.id)).toEqual(mode === "insert" ? ["right", "down", "entireRow", "entireColumn"] : ["left", "up", "entireRow", "entireColumn"]);
      expect(model.options.every(option => option.enabled)).toBe(true);
      expect(model.options.map(option => option.command.kind)).toEqual(["session.shiftSelectionCells", "session.shiftSelectionCells", "session.spliceSelection", "session.spliceSelection"]);
      expect(model.options.map(option => option.command.axis)).toEqual(["column", "row", "row", "column"]);
      expect(model.options.map(option => option.command.operation)).toEqual([mode, mode, mode === "insert" ? "insertBefore" : "delete", mode === "insert" ? "insertBefore" : "delete"]);
    }
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
  } finally {s.dispose();}
});
for (const axis of ["row", "column"] as const) for (const mode of ["insert", "delete"] as const) it(`uses the original selected ${axis} count for dialog ${mode} with exact history`, async () => {
  const s = create();
  try {
    const coord = (index: number) => axis === "row" ? {row: index, col: 0} : {row: 0, col: index};
    const first = `first ${axis}`, second = `second ${axis}`, afterLabel = axis === "row" ? "after rows" : "after columns";
    await s.execute({kind: "cells.write", sheetId, writes: mode === "insert" ? [{...coord(1), input: first}, {...coord(2), input: second}] : [{...coord(3), input: afterLabel}]});
    s.goTo(axis === "row" ? "C2:E3" : "B4:C6"); await s.requestCellShiftAvailability();
    const before = s.snapshot(), option = getWorkbookCellShiftDialogReadModel(before, mode).options.find(option => option.id === (axis === "row" ? "entireRow" : "entireColumn"))!;
    expect(option.enabled).toBe(true); expect(await s.execute(option.command)).toMatchObject({status: "committed"});
    const after = s.snapshot(); expect(after.selection).toEqual(before.selection);
    if (mode === "insert") {
      expect(after.workbook.cell(sheetId, coord(1))).toBeUndefined(); expect(after.workbook.cell(sheetId, coord(2))).toBeUndefined();
      expect(after.workbook.cell(sheetId, coord(3))?.input).toBe(first); expect(after.workbook.cell(sheetId, coord(4))?.input).toBe(second);
    } else expect(after.workbook.cell(sheetId, coord(1))?.input).toBe(afterLabel);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
it("moves the original copied cell down and retargets its formula as one history operation", async () => {
  const s = create();
  try {
    await s.pasteText("10\t\t=A1\n20"); s.goTo("A1"); s.copySelection(); await s.requestCellShiftAvailability();
    const before = s.snapshot(), option = getWorkbookCellShiftDialogReadModel(before, "insert").options.find(option => option.id === "down")!;
    expect(await s.execute(option.command)).toMatchObject({status: "committed"});
    const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1); expect(after.clipboardOverlayVisible).toBe(false);
    expect(after.workbook.cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 10});
    expect(after.workbook.cell(sheetId, {row: 0, col: 2})?.input).toBe("=A2");
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
  } finally {s.dispose();}
});
it("disables original partial table shifts and chooses entire-row insertion", async () => {
  const s = create();
  try {
    await s.pasteText("Name\tValue"); await s.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}}); s.goTo("A1");
    await s.requestCellShiftAvailability(); const before = s.snapshot();
    expect(getWorkbookCellShiftDialogReadModel(before, "insert")).toMatchObject({defaultOptionId: "entireRow", enabled: true});
    for (const mode of ["insert", "delete"] as const) for (const option of getWorkbookCellShiftDialogReadModel(before, mode).options.slice(0, 2)) {
      expect(option.enabled).toBe(false); expect(await s.execute(option.command)).toMatchObject({status: "rejected"});
      expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    }
  } finally {s.dispose();}
});
it("disables and rejects all original dialog options inside the generated Pivot result", async () => {
  const s = create();
  try {
    await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30"); await s.execute({kind: "sheet.create", name: "Report"});
    expect(await s.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "onSourceChange"}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "units", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum"}, {id: "sales", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
    await s.selectCell("sheet-2", {row: 1, col: 1}); await s.requestCellShiftAvailability(); const before = s.snapshot();
    for (const mode of ["insert", "delete"] as const) {
      const model = getWorkbookCellShiftDialogReadModel(before, mode); expect(model.enabled).toBe(false);
      for (const option of model.options) {
        expect(option.enabled).toBe(false); expect(await s.execute(option.command)).toMatchObject({status: "rejected"});
        expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history); expect(s.snapshot().selection).toEqual(before.selection);
      }
    }
  } finally {s.dispose();}
});
