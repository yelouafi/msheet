import { describe, expect, expectTypeOf, it } from "vitest";
import type { CellData, SheetObject, Worksheet } from "@msheet/core/types";
import {
  type PivotSource,
  type SpreadsheetDocumentState,
  type WorkbookReferenceMoveCellFields,
  rewriteWorkbookReferencesForMove,
  WORKBOOK_REFERENCE_MOVE_CELL_FIELD_POLICY,
  WORKBOOK_REFERENCE_MOVE_DOCUMENT_FIELD_POLICY,
  WORKBOOK_REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY,
  WORKBOOK_REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY,
} from "../index";

function worksheet(id: string, name: string): Worksheet {
  return {
    id,
    name,
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
  };
}

describe("Workbook reference-move contract", () => {
  it("classifies every durable document owner family", () => {
    expectTypeOf<keyof typeof WORKBOOK_REFERENCE_MOVE_DOCUMENT_FIELD_POLICY>()
      .toEqualTypeOf<keyof SpreadsheetDocumentState>();

    expect(WORKBOOK_REFERENCE_MOVE_DOCUMENT_FIELD_POLICY).toEqual({
      sheets: "visit",
      sheetOrder: "preserve",
      namedRanges: "visit",
      tables: "guard-and-visit",
      pivotSources: "dispatch",
      pivotTables: "preserve",
      sheetObjects: "dispatch",
      config: "preserve",
    });
  });

  it("classifies every CellData field by reference-bearing behavior", () => {
    expectTypeOf<keyof typeof WORKBOOK_REFERENCE_MOVE_CELL_FIELD_POLICY>()
      .toEqualTypeOf<keyof CellData>();
    expectTypeOf<keyof WorkbookReferenceMoveCellFields>()
      .toEqualTypeOf<"input" | "hyperlink">();

    expect(WORKBOOK_REFERENCE_MOVE_CELL_FIELD_POLICY).toEqual({
      input: "formula-reference",
      value: "none",
      source: "none",
      format: "none",
      spill: "none",
      hyperlink: "range-hyperlink-reference",
      note: "none",
      commentThread: "none",
    });
  });

  it("classifies every PivotSource and SheetObject kind", () => {
    expectTypeOf<keyof typeof WORKBOOK_REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY>()
      .toEqualTypeOf<PivotSource["kind"]>();
    expectTypeOf<keyof typeof WORKBOOK_REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY>()
      .toEqualTypeOf<SheetObject["kind"]>();

    expect(WORKBOOK_REFERENCE_MOVE_PIVOT_SOURCE_KIND_POLICY).toEqual({
      range: "range-reference",
      table: "stable-table-id",
    });
    expect(WORKBOOK_REFERENCE_MOVE_SHEET_OBJECT_KIND_POLICY).toEqual({
      chart: "chart-references",
      slicer: "stable-pivot-ids",
      image: "none",
    });
  });

  it("runtime-dispatches explicitly preserved PivotSource and SheetObject kinds", () => {
    const tableSource = {
      id: "pivot-source",
      kind: "table" as const,
      revision: 3,
      tableId: "table",
    };
    const slicer = {
      id: "slicer",
      kind: "slicer" as const,
      name: "Slicer",
      sheetId: "refs",
      anchor: {
        cell: { row: 8, col: 8 },
        offsetX: 0,
        offsetY: 0,
        width: 200,
        height: 100,
      },
      zIndex: 1,
      slicer: {
        sourceId: "pivot-source",
        fieldId: "field",
        pivotTableIds: ["pivot-table"],
      },
    };
    const image = {
      id: "image",
      kind: "image" as const,
      name: "Image",
      sheetId: "refs",
      anchor: {
        cell: { row: 12, col: 8 },
        offsetX: 0,
        offsetY: 0,
        width: 200,
        height: 100,
      },
      zIndex: 2,
      image: { contentType: "image/png" as const, data: "AA==" },
    };
    const state: SpreadsheetDocumentState = {
      sheets: {
        source: worksheet("source", "Source"),
        target: worksheet("target", "Target"),
        refs: worksheet("refs", "Refs"),
      },
      sheetOrder: ["source", "target", "refs"],
      namedRanges: {},
      tables: {},
      pivotSources: { "pivot-source": tableSource },
      pivotTables: {},
      sheetObjects: { slicer, image },
      config: { rows: 100, cols: 50 },
    };

    expect(rewriteWorkbookReferencesForMove(state, {
      sourceSheetId: "source",
      targetSheetId: "target",
      sourceRange: {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
      targetStart: { row: 2, col: 2 },
    })).toEqual({ ok: true });
    expect(state.pivotSources["pivot-source"]).toBe(tableSource);
    expect(state.sheetObjects.slicer).toBe(slicer);
    expect(state.sheetObjects.image).toBe(image);
  });
});
