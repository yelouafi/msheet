import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentNames } from "../features/document-names";
import { resolveStoredName } from "../features/names";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const sheets = {s: {name: "Sheet", gridRows: 10, gridCols: 10}};
const name = () => ({name: "Rate", sheetId: "s", start: {row: 1, col: 1}, end: {row: 2, col: 2}});
const decode = (input: unknown) => decodeDocumentNames(input, sheets, budget());

it("round-trips exported scoped ranges and formula names with their exact bases", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "name.setRange", name: "Rate", sheetId: "sheet-1", start: {row: 1, col: 1}, end: {row: 2, col: 2}})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", scope: {kind: "worksheet", sheetId: "sheet-1"},
    baseCell: {row: 4, col: 3}, refersTo: "=A1+1", comment: " basis "})).status).toBe("committed");
  const source = runtime.snapshot().document();
  expect(decodeDocumentNames(JSON.parse(JSON.stringify(source.namedRanges)), source.sheets, budget())).toEqual(source.namedRanges);
});

it("preserves local shadowing, omitted scope, broken references and Pivot ownership", () => {
  const input = {RATE: name(), "worksheet:s:RATE": {...name(), scope: {kind: "worksheet", sheetId: "s"}, refersTo: "=#REF!", baseCell: {row: 4, col: 3}},
    DELETED: {...name(), name: "Deleted", sheetId: "gone", referenceError: "#REF!"},
    REPORT: {...name(), name: "Report", source: {kind: "pivotTableResult", pivotTableId: "p"}}};
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  expect(resolveStoredName(decoded, "Rate", "s", undefined, () => undefined, null)).toBe(decoded["worksheet:s:RATE"]);
  expect(decoded.RATE).not.toHaveProperty("scope");
  input.RATE.start.row = 9;
  expect(decoded.RATE.start.row).toBe(1); expect(Object.isFrozen(decoded.RATE.start)).toBe(true);
});

it.each([
  {name: "A1"}, {sheetId: "missing"}, {scope: {kind: "worksheet", sheetId: "missing"}},
  {scope: {kind: "workbook", sheetId: "s"}}, {start: {row: 10, col: 0}}, {baseCell: {row: -1, col: 0}},
  {refersTo: "A1"}, {referenceError: "#VALUE!"}, {comment: "x".repeat(256)},
  {source: {kind: "pivotTableResult", pivotTableId: ""}},
  {source: {kind: "pivotTableResult", pivotTableId: "p"}, refersTo: "=1"},
].map(patch => ({patch})))("rejects malformed saved names: $patch", ({patch}) => {
  expect(() => decode({RATE: {...name(), ...patch}})).toThrow(TypeError);
});

it("rejects storage aliases, inherited scope targets, accessors and exhausted budgets", () => {
  expect(() => decode({rate: name()})).toThrow("storage key");
  expect(() => decode({"worksheet:toString:RATE": {...name(), scope: {kind: "worksheet", sheetId: "toString"}}})).toThrow(TypeError);
  const getter = vi.fn(() => "Rate"), input = name(); Object.defineProperty(input, "name", {get: getter});
  expect(() => decode({RATE: input})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentNames({RATE: name(), OTHER: {...name(), name: "Other"}}, sheets, budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});
