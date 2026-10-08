import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import type { WorksheetProtection } from "@msheet/core/types";
import { checkStructuralCommandProtection as check } from "../features/structural-command-protection";
import { AxisSplice } from "../internal/axis-splice";
import { CellEditor } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareStructuralCandidate } from "../prepare-structural-candidate";
import { createFormulaEnvironment } from "../formula-environment";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const sheet = (protection: WorksheetProtection) => ({gridRows: 10, gridCols: 4, cells: null, protection});

it("requires the corresponding row or column permission before structural changes", () => {
  const source = sheet({permissions: {...defaults, insertRows: true}});
  expect(check(source, "row", new AxisSplice("insert", 10, 2, 1), budget())).toBeUndefined();
  expect(check(source, "col", new AxisSplice("insert", 4, 2, 1), budget())).toMatchObject({code: "worksheetProtected"});
  expect(check(source, "row", new AxisSplice("delete", 10, 2, 1), budget())).toMatchObject({code: "worksheetProtected"});
});
it("requires full editable deletion coverage, combining open ranges and explicitly unlocked cells", () => {
  const source = sheet({permissions: {...defaults, deleteRows: true}, editableRanges: [
    {name: "Open", access: {kind: "open"}, ranges: [range(1, 0, 1, 2), range(1, 0, 1, 2)]},
    {name: "Password", access: {kind: "password", verifier: {kind: "legacy", hash: "ABCD"}}, ranges: [range(1, 3, 1, 3)]},
  ]});
  const splice = new AxisSplice("delete", 10, 1, 1);
  expect(check(source, "row", splice, budget())).toMatchObject({code: "worksheetProtected"});
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 3, {content: {kind: "literal", value: null, input: ""}, format: {locked: false}});
  expect(check({...source, cells: editor.finish().cells}, "row", splice, budget())).toBeUndefined();
});
it("authorizes huge open bands without enumerating blank cells", () => {
  const source = {gridRows: 1000000000, gridCols: 1000000000, cells: null,
    protection: {permissions: {...defaults, deleteRows: true}, editableRanges: [
      {name: "Open", access: {kind: "open" as const}, ranges: [range(0, 0, 999999998, 999999999)]},
    ]}};
  const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 5, maxMaterializedCells: 10, maxDependencyEdges: 100}));
  expect(check(source, "row", new AxisSplice("delete", 1000000000, 0, 999999999), limited)).toBeUndefined();
});
it("checks the original protected snapshot before preparing a candidate", () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 4}, () => {}), base = runtime.read().state;
  const protectedState = ownData({...base, document: {...base.document, sheets: {...base.document.sheets,
    "sheet-1": {...base.document.sheets["sheet-1"], protection: {permissions: {...defaults, deleteRows: true}, editableRanges: [
      {name: "Next row", access: {kind: "open" as const}, ranges: [range(2, 0, 2, 3)]},
    ]}},
  }}});
  const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);
  expect(prepareStructuralCandidate(protectedState, "sheet-1", "row", "delete", 1, 1, registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "worksheetProtected"});
  const allowed = prepareStructuralCandidate(protectedState, "sheet-1", "row", "delete", 2, 1, registry, limits, new Date(0), budget());
  expect(allowed.status).toBe("prepared");
  expect(protectedState.document.sheets["sheet-1"].gridRows).toBe(10);
  expect(runtime.read().state).toBe(base);
});
