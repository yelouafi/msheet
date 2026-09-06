import { renameTableRefsInFormula, renameNamedRangeQualifierRefsInFormula } from "@msheet/formula-language";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareSheetReferenceRename, prepareFormulaRewrite } from "../features/sheet-references";
import { prepareSheetRemoval } from "../features/sheet-removal";
import { prepareStructuralNameBindings } from "../features/structural-name-bindings";
import { createNameFormulaReader } from "../features/name-formula-reader";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import { AxisSplice } from "../internal/axis-splice";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { RuleReferenceTransform } from "../model/rule-formula-binding";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaEnvironment([]);
async function fixture(formula = "=Sheet1!$B6+Data!$C$3") {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Data"});
  await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: formula});
  const original = runtime.read(), state = original.state;
  const [key, name] = Object.entries(state.document.namedRanges)[0];
  const callers = Object.values(state.document.sheets).map(sheet => ({...sheet, gridRows: sheet.id === "sheet-1" ? 19 : 20}));
  const formulaBindings = prepareStructuralNameBindings(name, callers, state.document.sheets["sheet-1"], "row", new AxisSplice("insert", 19, 5, 1), budget());
  return {runtime, original, key, input: {sheets: state.document.sheets, tables: state.document.tables,
    programs: state.calculation.programs, names: ownData({...state.document.namedRanges, [key]: {...name, formulaBindings}})}};
}
it("renames sheet references in named programs while preserving caller history", async () => {
  const {input, key, original, runtime} = await fixture();
  const renamed = prepareSheetReferenceRename({...input, renamedSheetId: "sheet-1", oldName: "Sheet1", newName: "Renamed", budget: budget()});
  const name = renamed.names[key];
  expect(name.refersTo).toBe("=Renamed!$B6+Data!$C$3");
  const reader = createNameFormulaReader(budget(), registry);
  expect(reader.resolve(name, {sheetId: "sheet-1", cell: {row: 11, col: 0}})).toBe("=Renamed!$B17+Data!$C$3");
  const sheets = {...input.sheets, "sheet-1": {...input.sheets["sheet-1"], name: "Renamed"}};
  expect(decodeDocumentNameBindings(name.formulaBindings, name, sheets, budget())).toEqual(name.formulaBindings);
  expect(runtime.read()).toBe(original);
});
it("retires deleted callers and prevents deleted sheet references reconnecting on name reuse", async () => {
  const {input, key} = await fixture();
  const removal = prepareSheetRemoval({sheetId: "sheet-1", sheets: input.sheets, order: ["sheet-1", "sheet-2"],
    names: input.names, tables: [], pivotSources: [], pivots: []});
  if (removal.status !== "prepared") throw Error(removal.status);
  const rewritten = prepareFormulaRewrite({...input, names: removal.names, sheets: {"sheet-2": input.sheets["sheet-2"]},
    budget: budget(), bindingTransform: {kind: "deleteSheet", sheetId: "sheet-1", sheetName: "Sheet1"}, rewrite: formula => formula});
  const name = rewritten.names[key];
  expect(name.sheetId).toBe("sheet-2");
  expect(name.refersTo).toBe("=#REF!+Data!$C$3");
  expect(name.formulaBindings?.map(owner => owner.callerSheetId)).toEqual(["sheet-2"]);
  const reader = createNameFormulaReader(budget(), registry);
  expect(reader.resolve(name, {sheetId: "sheet-2", cell: {row: 11, col: 0}})).toBe("=#REF!+Data!$C$3");
  expect(decodeDocumentNameBindings(name.formulaBindings, name, rewritten.sheets, budget())).toEqual(name.formulaBindings);
  const reused = prepareSheetReferenceRename({...rewritten, programs: input.programs, renamedSheetId: "sheet-2",
    oldName: "Data", newName: "Sheet1", budget: budget()});
  expect(reader.resolve(reused.names[key], {sheetId: "sheet-2", cell: {row: 11, col: 0}})).toBe("=#REF!+Sheet1!$C$3");
});
it("requires an explicit lifecycle transform for a bound name", async () => {
  const {input} = await fixture();
  expect(() => prepareFormulaRewrite({...input, rewrite: formula => formula, budget: budget()})).toThrow("explicit lifecycle transform");
});

it.each([
  {transform: {kind: "renameTable", oldName: "Sales", newName: "Revenue"}, expected: "=Revenue[Amount]+Book!Rate"},
  {transform: {kind: "renameWorkbook", oldName: "Book", newName: "Ledger"}, expected: "=Sales[Amount]+Ledger!Rate"},
] satisfies {transform: RuleReferenceTransform; expected: string}[])("retains named history for $transform.kind", async ({transform, expected}) => {
  const {input, key} = await fixture("=Sales[Amount]+Book!Rate");
  const rewritten = prepareFormulaRewrite({...input, budget: budget(), bindingTransform: transform, rewrite: formula => transform.kind === "renameTable"
    ? renameTableRefsInFormula(formula, transform.oldName, transform.newName)
    : renameNamedRangeQualifierRefsInFormula(formula, transform.oldName, transform.newName)});
  const name = rewritten.names[key];
  expect(name.refersTo).toBe(expected);
  expect(createNameFormulaReader(budget(), registry).resolve(name, {sheetId: "sheet-1", cell: {row: 11, col: 0}})).toBe(expected);
  expect(decodeDocumentNameBindings(name.formulaBindings, name, input.sheets, budget())).toEqual(name.formulaBindings);
});
