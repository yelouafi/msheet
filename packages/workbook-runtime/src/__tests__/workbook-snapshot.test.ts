import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { ErrorType } from "@msheet/core/errors";

it("captures sheet order, identity and content independently of subsequent commands", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]});
  const before = runtime.snapshot();
  await runtime.execute({kind: "sheet.create", name: "Second", index: 0});
  await runtime.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Renamed"});
  const edit = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}]});
  expect(edit.status).toBe("committed");
  if (edit.status !== "committed") throw new Error("Expected edit");
  const after = runtime.snapshot();
  expect(before.sheets.map(sheet => sheet.name)).toEqual(["Sheet1"]);
  expect(after.sheets.map(sheet => sheet.name)).toEqual(["Second", "Renamed"]);
  expect(before.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  expect(after.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
  await runtime.restore(edit.commit.history, "undo");
  expect(after.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
  expect(runtime.snapshot().revision).toBeGreaterThan(after.revision);
  await runtime.execute({kind: "sheet.delete", sheetId: "sheet-1"});
  expect(after.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
  expect(() => runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toThrow(RangeError);
});

it("returns immutable plain errors and nested metadata without exposing storage", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1/0"}]});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {bgColor: "#ff0000"}}]});
  const snapshot = runtime.snapshot(), cell = snapshot.cell("sheet-1", {row: 0, col: 0})!;
  expect(cell.value).toMatchObject({kind: "error", type: ErrorType.DIV0});
  expect(Object.isFrozen(cell.value)).toBe(true); expect(Object.isFrozen(cell.format)).toBe(true);
  expect(Object.keys(snapshot).sort()).toEqual(["adjacentNumericRanges", "authoredFormat", "axisFormatRuns", "canShowPivotDetails", "captureCopyRanges", "captureRange", "cell", "cellEditorInput", "cellLayoutFacts", "cells", "chartData", "chartSeriesDefinitions", "colorTheme", "conditionalFormatFormulaInput", "conditionalFormatPivotScope", "contentIdentity", "currentRegion", "currentRegionWithinCellLimit", "customColors", "dataValidation", "defaultTextColor", "definedNameFormula", "definedNameValue", "document", "documentAsync", "filterReapplyStatus", "findCells", "findMatchReplaceBlock", "findReplaceTargets", "findReplacements", "format", "formats", "formulaAssist", "formulaReferences", "isFormulaFunction", "localizeFormula", "mergeOptions", "namedRanges", "nonBlankCells", "object", "objects", "pivotCellStyles", "pivotDetails", "pivotEditor", "pivotFieldHeaders", "pivotFormulaReference", "pivotMemberControls", "pivotMembers", "pivotReports", "pivotResultForRange", "pivotSelectedMembers", "pivotSelectionRanges", "pivotSource", "referenceCells", "resolvedBorders", "revision", "ruleFormulaRuns", "serializationReadModel", "settings", "sheet", "sheets", "slicerMembers", "sortProtection", "specialCellRanges", "staticNamedReference", "tables", "usedRange", "validationListFormulaAt", "visibleRanges", "volatileDependentFormulas"]);
  expect(Object.keys(snapshot.contentIdentity)).toEqual([]);
  expect(Object.isFrozen(snapshot.contentIdentity)).toBe(true);
  expect(Object.isFrozen(snapshot.sheets[0])).toBe(true);
  expect(() => { (cell.format as {bgColor: string}).bgColor = "#000000"; }).toThrow();
  expect(snapshot.cell("sheet-1", {row: 0, col: 0})?.format?.bgColor).toBe("#ff0000");
});

it("reads a retained rectangle in row order with spills, errors and blank metadata", async () => {
  const runtime = new WorkbookRuntime({rows: 5, cols: 5}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "={1,2}"}, {row: 1, col: 1, input: "=1/0"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
    {row: 1, col: 2, format: {bgColor: "#ff0000"}},
  ]})).status).toBe("committed");
  const snapshot = runtime.snapshot(), range = {start: {row: 2, col: 2}, end: {row: 0, col: 0}};
  const entries = snapshot.cells("sheet-1", range);
  expect(entries.map(({row, col}) => [row, col])).toEqual([[0, 0], [0, 1], [1, 1], [1, 2]]);
  for (const entry of entries) expect(entry.cell).toEqual(snapshot.cell("sheet-1", entry));
  expect(entries[1].cell.spill?.kind).toBe("child");
  expect(entries[2].cell.value).toMatchObject({kind: "error", type: ErrorType.DIV0});
  expect(entries[3].cell.format?.bgColor).toBe("#ff0000");
  expect(Object.isFrozen(entries)).toBe(true);
  expect(Object.isFrozen(entries[0])).toBe(true);
  expect(() => { (entries[3].cell.format as {bgColor: string}).bgColor = "#000000"; }).toThrow();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}]});
  expect(snapshot.cells("sheet-1", range)).toEqual(entries);
  expect(runtime.snapshot().cells("sheet-1", range)).not.toEqual(entries);
});

it("rejects invalid region bounds and sheet qualifiers rather than clipping", () => {
  const snapshot = new WorkbookRuntime({rows: 2, cols: 2}, () => {}).snapshot();
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect(snapshot.cells("sheet-1", range)).toEqual([]);
  expect(() => snapshot.cells("missing", range)).toThrow(RangeError);
  expect(() => snapshot.cells("sheet-1", {...range, sheet: "Sheet1"})).toThrow(RangeError);
  for (const col of [-1, 0.5, 2, Infinity]) {
    expect(() => snapshot.cells("sheet-1", {...range, end: {row: 1, col}})).toThrow(RangeError);
  }
});

it.each(["maxArrayCells", "maxCellReads", "maxMaterializedCells"] as const)(
  "bounds blank region work by %s without poisoning later reads or commands", async limit => {
    const runtime = new WorkbookRuntime({rows: 10, cols: 10, calculationLimits: {[limit]: 3}}, () => {});
    const snapshot = runtime.snapshot();
    expect(() => snapshot.cells("sheet-1", {start: {row: 0, col: 0}, end: {row: 1, col: 1}})).toThrow(`Calculation limit exceeded: ${limit}`);
    for (let index = 0; index < 10; index++) {
      expect(snapshot.cells("sheet-1", {start: {row: 0, col: 0}, end: {row: 0, col: 2}})).toEqual([]);
    }
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  },
);

it("distinguishes blank cells from invalid coordinates and missing sheets", () => {
  const snapshot = new WorkbookRuntime({rows: 2, cols: 2}, () => {}).snapshot();
  expect(snapshot.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(() => snapshot.cell("missing", {row: 0, col: 0})).toThrow(RangeError);
  for (const row of [-1, 0.5, 2, Infinity]) expect(() => snapshot.cell("sheet-1", {row, col: 0})).toThrow(RangeError);
});

it("captures spill content and permits repeated reads without changing command resources", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1,2}"}]})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  for (let index = 0; index < 20; index++) {
    expect(snapshot.cell("sheet-1", {row: 0, col: 1})).toMatchObject({value: {kind: "number", value: 2},
      spill: {kind: "child", anchor: {row: 0, col: 0}}});
  }
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "4"}]});
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})).toBeUndefined();
  expect(snapshot.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 2});
});
