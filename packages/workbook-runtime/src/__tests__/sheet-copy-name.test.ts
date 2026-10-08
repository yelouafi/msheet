import { expect, it } from "vitest";
import { copySheetScopedName } from "../features/sheet-copy-name";
import { decodeDocumentNames } from "../features/document-names";
import { readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { ownData } from "../internal/owned-data";
import type { AuthoredName } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const owners = {source: {id: "s", name: "Data"}, target: {id: "copy", name: "Copied"}, tables: [{from: "Sales", to: "Sales_2"}], pivotIds: {p: "new-p"}};
const sheets = {s: {...owners.source, gridRows: 10, gridCols: 5}, other: {id: "other", name: "Other", gridRows: 10, gridCols: 5}};
const origin = {row: 0, col: 0};

it("preserves inherited formula history and complete caller coverage on a copied scoped name", () => {
  const name = ownData<AuthoredName>({name: "Amount", sheetId: "s", start: origin, end: origin, baseCell: origin,
    scope: {kind: "worksheet", sheetId: "s"}, refersTo: "=Data!A2+SUM(Sales[Amount])", comment: "Keep",
    formulaBindings: Object.values(sheets).map(caller => ({callerSheetId: caller.id, bindings: [{
      range: {start: origin, end: {row: 9, col: 4}}, basis: {formula: "=Data!A1+SUM(Sales[Amount])", anchor: origin,
        host: {id: caller.id, name: caller.name}, target: owners.source, referenceHost: owners.source}, transforms: [],
    }]}))});
  const copied = copySheetScopedName(name, owners, sheets, budget());
  expect(copied.name).toMatchObject({scope: {kind: "worksheet", sheetId: "copy"}, sheetId: "copy", refersTo: "=Copied!A2+SUM(Sales_2[Amount])", comment: "Keep"});
  const caller = (id: string) => copied.name.formulaBindings!.find(value => value.callerSheetId === id)!.bindings[0]!;
  expect(readStructuralFormulaBinding(caller("copy"), origin, budget())).toBe("=Copied!A1+SUM(Sales_2[Amount])");
  expect(readStructuralFormulaBinding(caller("s"), origin, budget())).toBe("=Copied!A2+SUM(Sales_2[Amount])");
  const catalog = {...sheets, copy: {...sheets.s, ...owners.target}};
  expect(decodeDocumentNames(JSON.parse(JSON.stringify({[copied.key]: copied.name})), catalog, budget())[copied.key]).toEqual(copied.name);
  expect(name.formulaBindings![0]!.callerSheetId).toBe("s");
});

it("copies local and external range/Pivot targets while preserving tombstones", () => {
  const base = {name: "Result", sheetId: "s", start: origin, end: origin, scope: {kind: "worksheet" as const, sheetId: "s"}};
  const local = copySheetScopedName(ownData({...base, source: {kind: "pivotTableResult" as const, pivotTableId: "p"}}), owners, sheets, budget());
  expect(local.name).toMatchObject({sheetId: "copy", source: {pivotTableId: "new-p"}});
  const external = copySheetScopedName(ownData({...base, sheetId: "other", source: {kind: "pivotTableResult" as const, pivotTableId: "external"}}), owners, sheets, budget());
  expect(external.name).toMatchObject({sheetId: "other", source: {pivotTableId: "external"}});
  const broken = copySheetScopedName(ownData({...base, sheetId: "retired", referenceError: "#REF!" as const}), owners, sheets, budget());
  expect(broken.name).toMatchObject({sheetId: "retired", referenceError: "#REF!"});
  expect(() => copySheetScopedName(ownData({...base, scope: {kind: "workbook" as const}}), owners, sheets, budget())).toThrow("worksheet-scoped");
});
