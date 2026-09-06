import { expect, it } from "vitest";
import { copySheetPivotSource } from "../features/sheet-copy-pivot-source";
import { decodeDocumentPivotSources } from "../features/document-pivot-sources";
import { ownData } from "../internal/owned-data";
import type { PivotSource } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const mapping = {sheets: {s: "copy"}, tables: {t: "new-t"}, pivotSources: {p: "new-p"}, pivotFields: {a: "new-a", b: "new-b"}};
const range = {start: {row: 0, col: 0}, end: {row: 5, col: 1}};

it("copies every Pivot source shape without resetting revisions, geometry or refresh policy", () => {
  const sources: PivotSource[] = [
    {id: "p", kind: "range", sheetId: "s", revision: 4, range, fieldIds: ["a", "b"], refreshPolicy: "manual"},
    {id: "p", kind: "table", tableId: "t", revision: 7, refreshPolicy: "onSourceChange"},
    {id: "p", kind: "region", sheetId: "s", revision: 3, fields: [{id: "a", name: "A", sourceColumn: 0}, {id: "b", name: "B", sourceColumn: 1}],
      headerRow: null, dataRange: null, refreshPolicy: "manual"},
  ];
  for (const input of sources) {
    const source = ownData(input), before = JSON.stringify(source);
    const copied = copySheetPivotSource(source, mapping, budget());
    expect(copied).toMatchObject({id: "new-p", revision: source.revision, refreshPolicy: source.refreshPolicy});
    if (copied.kind === "table") expect(copied.tableId).toBe("new-t");
    else {
      expect(copied.sheetId).toBe("copy");
      expect(copied.kind === "range" ? copied.fieldIds : copied.fields.map(field => field.id)).toEqual(["new-a", "new-b"]);
    }
    expect(decodeDocumentPivotSources(JSON.parse(JSON.stringify({"new-p": copied})),
      {copy: {gridRows: 30, gridCols: 10}}, {"new-t": {id: "new-t"}}, budget())["new-p"]).toEqual(copied);
    expect(JSON.stringify(source)).toBe(before);
    expect(Object.isFrozen(copied)).toBe(true);
  }
});

it("rejects external or incompletely mapped sources and field collisions", () => {
  const source = ownData<PivotSource>({id: "p", kind: "range", sheetId: "s", revision: 4, range, fieldIds: ["a", "b"], refreshPolicy: "manual"});
  expect(() => copySheetPivotSource(source, {...mapping, sheets: {}}, budget())).toThrow("source owner");
  expect(() => copySheetPivotSource(source, {...mapping, pivotFields: {a: "new-a"}}, budget())).toThrow("source owner");
  expect(() => copySheetPivotSource(source, {...mapping, pivotFields: {a: "same", b: "same"}}, budget())).toThrow("Duplicate");
  expect(() => copySheetPivotSource(source, mapping,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(source).toMatchObject({fieldIds: ["a", "b"]});
});
