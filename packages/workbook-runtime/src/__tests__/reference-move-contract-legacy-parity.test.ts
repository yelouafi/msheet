import {REFERENCE_MOVE_DOCUMENT_FIELD_POLICY, type ReferenceMoveDocumentFields} from "../reference-move-document-contract";
import {expect, expectTypeOf, it} from "vitest";
import type {AuthoredCell, AuthoredWorkbook, PivotSource} from "../model/workbook";
import type {SheetObject} from "../model/chart";
import {REFERENCE_MOVE_CELL_FIELD_POLICY,
  REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY, REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY,
  type ReferenceMoveCellFields} from "../features/reference-move-contract";
import {movePivotSources} from "../features/move-pivot-sources";
import {moveChartReferences} from "../features/move-chart-references";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
it("classifies every authored document owner and requires every visited family in move composition", () => {
  expectTypeOf<keyof typeof REFERENCE_MOVE_DOCUMENT_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredWorkbook>();
  expectTypeOf<keyof ReferenceMoveDocumentFields>().toEqualTypeOf<"sheets" | "namedRanges" | "tables" | "pivotSources" | "sheetObjects">();
  expect(REFERENCE_MOVE_DOCUMENT_FIELD_POLICY).toEqual({sheets: "visit", sheetOrder: "preserve", namedRanges: "visit", tables: "guard-and-visit",
    pivotSources: "dispatch", pivotTables: "preserve", sheetObjects: "dispatch", defaultGrid: "preserve", settings: "preserve", customColors: "preserve", colorTheme: "preserve", defaultTextColor: "preserve"});
});
it("classifies every authored cell field and requires all reference-bearing fields", () => {
  expectTypeOf<keyof typeof REFERENCE_MOVE_CELL_FIELD_POLICY>().toEqualTypeOf<keyof AuthoredCell>();
  expectTypeOf<keyof ReferenceMoveCellFields>().toEqualTypeOf<"content" | "hyperlink">();
  expect(REFERENCE_MOVE_CELL_FIELD_POLICY).toEqual({content: "formula-reference", hyperlink: "range-hyperlink-reference",
    format: "none", note: "none", commentThread: "none"});
});
it("classifies every source and object kind including explicit region source geometry", () => {
  expectTypeOf<keyof typeof REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY>().toEqualTypeOf<PivotSource["kind"]>();
  expectTypeOf<keyof typeof REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY>().toEqualTypeOf<SheetObject["kind"]>();
  expect(REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY).toEqual({range: "range-reference", table: "stable-table-id", region: "header-and-data-references"});
  expect(REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY).toEqual({chart: "chart-references", slicer: "stable-pivot-ids", image: "none"});
});
it("dispatches preserved table sources, slicers and images without replacing their identities", () => {
  const source = ownData<PivotSource>({id: "pivot-source", kind: "table", revision: 3, tableId: "table", refreshPolicy: "manual"});
  const slicer = ownData<SheetObject>({id: "slicer", kind: "slicer", name: "Slicer", sheetId: "refs",
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 200, height: 100}, zIndex: 1,
    slicer: {sourceId: "pivot-source", fieldId: "field", pivotTableIds: ["pivot-table"]}});
  const image = ownData<SheetObject>({id: "image", kind: "image", name: "Image", sheetId: "refs",
    anchor: {cell: {row: 12, col: 8}, offsetX: 0, offsetY: 0, width: 200, height: 100}, zIndex: 2,
    image: {contentType: "image/png", data: "AA=="}});
  const move = {sourceSheetId: "source", targetSheetId: "target", targetSheetName: "Target",
    bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}}, start: {row: 2, col: 2}};
  const budget = createCalculationBudget(resolveCalculationLimits());
  const sources = ownData({"pivot-source": source}), objects = ownData({slicer, image});
  const movedSources = movePivotSources(sources, move, budget), movedObjects = moveChartReferences(objects, move, budget);
  expect(movedSources).toBe(sources); expect(movedSources["pivot-source"]).toBe(source);
  expect(movedObjects).toBe(objects); expect(movedObjects.slicer).toBe(slicer); expect(movedObjects.image).toBe(image);
});
