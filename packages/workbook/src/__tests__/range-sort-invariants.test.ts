import { describe, expect, it } from "vitest";
import {
  createBorderEdgeKey,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  type BorderSide,
} from "@msheet/core/borders";
import { normalizeBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  CellData,
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
} from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import { WorkbookKernel } from "../WorkbookKernel";
import { snapshotCellBundle } from "./helpers/cell-bundle";
import { unsafeGetMutableEngineStateForTest } from "./helpers/unsafe-engine-state";

const SpreadsheetEngine = WorkbookKernel;
type SpreadsheetEngine = WorkbookKernel;

const SIDES = ["top", "right", "bottom", "left"] as const satisfies readonly BorderSide[];
const ROW_COLORS = ["#ccddff", "#ddffcc", "#ffddcc"] as const;
const BORDER_COLORS = [
  ["#111111", "#222222", "#333333", "#444444"],
  ["#551111", "#662222", "#773333", "#884444"],
  ["#115511", "#226622", "#337733", "#448844"],
] as const;

function commentThread(label: string): NonNullable<CellData["commentThread"]> {
  const personId = `11111111-1111-4111-8111-11111111111${label.length}`;
  return {
    persons: [{ id: personId, displayName: `${label} reviewer` }],
    comments: [{
      id: `22222222-2222-4222-8222-22222222222${label.length}`,
      personId,
      createdAt: "2026-08-21T10:00:00.000Z",
      text: `${label} comment`,
    }],
  };
}

function patchOwnedBorders(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
  rowIndex: number,
): void {
  engine.patchBorderEdges(sheetId, SIDES.map((side, sideIndex) => {
    const ref = getCellBorderEdgeRef(coord.row, coord.col, side);
    return {
      key: createBorderEdgeKey(ref.axis, ref.line, ref.offset),
      owner: getBorderEdgeOwnerForSide(side),
      style: {
        color: BORDER_COLORS[rowIndex]![sideIndex]!,
        width: sideIndex + 1,
        lineStyle: sideIndex % 2 === 0 ? "solid" as const : "dashed" as const,
      },
    };
  }));
}

function attachRowBundle(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  key: string,
  rowIndex: number,
): void {
  const coord = { row, col: 1 };
  engine.setCellInput(sheetId, row, 0, key);
  engine.setCellInput(sheetId, row, 1, `=A${row + 1}`);
  engine.formatCells(sheetId, [coord], {
    bold: rowIndex % 2 === 0,
    italic: rowIndex % 2 === 1,
    bgColor: ROW_COLORS[rowIndex]!,
    displayFormat: `0.${rowIndex}0`,
  });
  engine.setCellHyperlink(sheetId, row, 1, {
    kind: "external",
    target: `https://example.com/${key}`,
    tooltip: `${key} link`,
  });
  const cell = unsafeGetMutableEngineStateForTest(engine).sheets[sheetId]!.cells[`${row},1`]!;
  cell.note = { author: "Ada", text: `${key} note` };
  cell.commentThread = commentThread(key);
  patchOwnedBorders(engine, sheetId, coord, rowIndex);
  engine.addListDataValidationRule(sheetId, {
    ranges: [{ start: coord, end: coord }],
    values: [key],
    invalidBehavior: "warn",
  });
  engine.addConditionalFormatRule(sheetId, {
    ranges: [{ start: coord, end: coord }],
    condition: { type: "text", operator: "contains", value: key },
    format: { textColor: BORDER_COLORS[rowIndex]![0] },
  });
}

function createRichSortFixture(): {
  engine: SpreadsheetEngine;
  sheetId: string;
  bounds: { topLeft: CellCoord; bottomRight: CellCoord };
} {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 8 });
  const sheetId = engine.getState().sheetOrder[0]!;
  engine.setCellInput(sheetId, 0, 0, "Key");
  engine.setCellInput(sheetId, 0, 1, "Payload");
  ["c", "a", "b"].forEach((key, index) => (
    attachRowBundle(engine, sheetId, index + 1, key, index)
  ));
  engine.setCellInput(sheetId, 2, 4, "outside");
  engine.formatCells(sheetId, [{ row: 2, col: 4 }], { bgColor: "#abcdef" });
  engine.setCellHyperlink(sheetId, 2, 4, {
    kind: "external",
    target: "https://example.com/outside",
  });
  const outsideCell = unsafeGetMutableEngineStateForTest(engine).sheets[sheetId]!.cells["2,4"]!;
  outsideCell.note = { author: "Ada", text: "outside note" };
  outsideCell.commentThread = commentThread("outside");
  patchOwnedBorders(engine, sheetId, { row: 2, col: 4 }, 0);
  engine.addListDataValidationRule(sheetId, {
    ranges: [{ start: { row: 2, col: 4 }, end: { row: 2, col: 4 } }],
    values: ["outside"],
    invalidBehavior: "warn",
  });
  engine.addConditionalFormatRule(sheetId, {
    ranges: [{ start: { row: 2, col: 4 }, end: { row: 2, col: 4 } }],
    condition: { type: "text", operator: "contains", value: "outside" },
    format: { underline: true },
  });
  return {
    engine,
    sheetId,
    bounds: {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    },
  };
}

function withoutFormulaLocation(bundle: ReturnType<typeof snapshotCellBundle>) {
  return { ...bundle, input: null, formulaReferences: [] };
}

function expectSortedBundles(
  engine: SpreadsheetEngine,
  sheetId: string,
  expectedKeys: readonly string[],
  sourceBundles: ReadonlyMap<string, ReturnType<typeof snapshotCellBundle>>,
): void {
  expectedKeys.forEach((key, index) => {
    const row = index + 1;
    expect(engine.getCellData(sheetId, row, 0)?.input).toBe(key);
    const destination = snapshotCellBundle(engine, sheetId, { row, col: 1 });
    expect(destination.input).toBe(`=A${row + 1}`);
    expect(destination.formulaReferences).toEqual([{
      label: `A${row + 1}`,
      sheet: null,
      cells: [{ row, col: 0 }],
    }]);
    expect(withoutFormulaLocation(destination)).toEqual(
      withoutFormulaLocation(sourceBundles.get(key)!),
    );
  });
}

function rangesContain(ranges: readonly SelectionRange[], coord: CellCoord): boolean {
  return ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return coord.row >= bounds.topLeft.row
      && coord.row <= bounds.bottomRight.row
      && coord.col >= bounds.topLeft.col
      && coord.col <= bounds.bottomRight.col;
  });
}

function effectiveDataValidationFormula(
  rules: readonly DataValidationRule[],
  coord: CellCoord,
): string | null {
  const rule = rules.find((candidate) => rangesContain(candidate.ranges, coord));
  if (rule?.condition.kind !== "customFormula") return null;
  const anchor = rule.condition.formulaAnchor ?? normalizeBounds(rule.ranges[0]!).topLeft;
  return translateFormulaReferences(
    rule.condition.formula,
    coord.row - anchor.row,
    coord.col - anchor.col,
  );
}

function effectiveConditionalFormatFormula(
  rules: readonly ConditionalFormatRule[],
  coord: CellCoord,
): string | null {
  const rule = rules.find((candidate) => rangesContain(candidate.ranges, coord));
  if (rule?.condition.type !== "formula") return null;
  const anchor = normalizeBounds(rule.ranges[0]!).topLeft;
  return translateFormulaReferences(
    rule.condition.formula,
    coord.row - anchor.row,
    coord.col - anchor.col,
  );
}

describe("workbook sort row-bundle invariants", () => {
  it("range ascending sort permutes formulas, formats, annotations, owned borders, DV, and CF", () => {
    const { engine, sheetId, bounds } = createRichSortFixture();
    const sourceBundles = new Map(["c", "a", "b"].map((key, index) => [
      key,
      snapshotCellBundle(engine, sheetId, { row: index + 1, col: 1 }),
    ]));
    const outsideBefore = snapshotCellBundle(engine, sheetId, { row: 2, col: 4 });

    expect(engine.sortRangeByColumn(sheetId, bounds, 0, "asc")).toBe(true);

    expectSortedBundles(engine, sheetId, ["a", "b", "c"], sourceBundles);
    expect(snapshotCellBundle(engine, sheetId, { row: 2, col: 4 })).toEqual(outsideBefore);
  });

  it("table descending sort uses the same exact row-bundle permutation", () => {
    const { engine, sheetId, bounds } = createRichSortFixture();
    const table = engine.createTableFromRange(sheetId, bounds, { name: "RichRows" });
    expect(table).not.toBeNull();
    const sourceBundles = new Map(["c", "a", "b"].map((key, index) => [
      key,
      snapshotCellBundle(engine, sheetId, { row: index + 1, col: 1 }),
    ]));
    const outsideBefore = snapshotCellBundle(engine, sheetId, { row: 2, col: 4 });

    expect(engine.sortTableByColumns(table!.id, [{ columnIndex: 0, order: "desc" }]))
      .toMatchObject({ rowOrderChanged: true });

    expectSortedBundles(engine, sheetId, ["c", "b", "a"], sourceBundles);
    expect(snapshotCellBundle(engine, sheetId, { row: 2, col: 4 })).toEqual(outsideBefore);
  });

  it("color sort follows the same bundle-preserving row path", () => {
    const { engine, sheetId, bounds } = createRichSortFixture();
    engine.formatCells(sheetId, [{ row: 3, col: 0 }], { bgColor: "#00ff00" });
    const sourceBundles = new Map(["c", "a", "b"].map((key, index) => [
      key,
      snapshotCellBundle(engine, sheetId, { row: index + 1, col: 1 }),
    ]));
    const outsideBefore = snapshotCellBundle(engine, sheetId, { row: 2, col: 4 });

    expect(engine.sortRangeByColor(sheetId, bounds, 0, "bgColor", "#00ff00")).toBe(true);

    expectSortedBundles(engine, sheetId, ["b", "c", "a"], sourceBundles);
    expect(snapshotCellBundle(engine, sheetId, { row: 2, col: 4 })).toEqual(outsideBefore);
  });

  it("does not add a formula anchor to literal-only numeric validation during sort", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 6, cols: 4 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Key");
    engine.setCellInput(sheetId, 1, 0, "b");
    engine.setCellInput(sheetId, 2, 0, "a");
    engine.setCellInput(sheetId, 1, 1, "2");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }],
      mode: "wholeNumber",
      operator: "between",
      operand: 1,
      operand2: 10,
    });
    const before = structuredClone(
      engine.createDocumentSnapshot().sheets[sheetId]!.dataValidationRules,
    );

    expect(engine.sortRangeByColumn(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, 0, "asc")).toBe(true);

    expect(engine.getState().sheets[sheetId]!.dataValidationRules).toEqual(before);
    expect(engine.createWorkbookDocument().sheets[sheetId]!.dataValidationRules)
      .toEqual(before);
  });

  it("rejects sorting a spill footprint without changing its anchor or children", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 6 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Key");
    engine.setCellInput(sheetId, 0, 1, "Spill");
    engine.setCellInput(sheetId, 1, 0, "b");
    engine.setCellInput(sheetId, 2, 0, "a");
    engine.setCellInput(sheetId, 1, 1, "=SEQUENCE(2)");
    const before = [
      snapshotCellBundle(engine, sheetId, { row: 1, col: 1 }),
      snapshotCellBundle(engine, sheetId, { row: 2, col: 1 }),
    ];
    expect(before.map((bundle) => bundle.spill)).toEqual([
      { kind: "anchor", height: 2, width: 1 },
      { kind: "child", anchorOffset: { row: -1, col: 0 } },
    ]);

    expect(engine.sortRangeByColumn(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, 0, "asc")).toBe(false);
    expect([
      snapshotCellBundle(engine, sheetId, { row: 1, col: 1 }),
      snapshotCellBundle(engine, sheetId, { row: 2, col: 1 }),
    ]).toEqual(before);
  });

  it("splits non-uniform formula DV/CF permutations while preserving exact effective formulas outside", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Key");
    engine.setCellInput(sheetId, 0, 1, "Payload");
    ["c", "a", "b"].forEach((value, index) => {
      engine.setCellInput(sheetId, index + 1, 0, value);
      engine.setCellInput(sheetId, index + 1, 1, String(index + 1));
    });
    const ranges: SelectionRange[] = [
      { start: { row: 1, col: 1 }, end: { row: 1, col: 3 } },
      { start: { row: 2, col: 1 }, end: { row: 2, col: 1 } },
      { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
    ];
    const validationId = engine.addCustomFormulaDataValidationRule(sheetId, {
      ranges,
      formula: "=A2>0",
      formulaAnchor: { row: 1, col: 1 },
      invalidBehavior: "warn",
    });
    const conditionalFormatId = engine.addConditionalFormatRule(sheetId, {
      ranges,
      condition: { type: "formula", formula: "=A2>0" },
      format: { bold: true },
    });
    expect(validationId).not.toBeNull();
    expect(conditionalFormatId).not.toBeNull();
    const validationBefore = engine.getDataValidationRules(sheetId);
    const conditionalBefore = engine.createDocumentSnapshot().sheets[sheetId]!.conditionalFormats!;
    const sourceEffective = {
      movedDown: effectiveDataValidationFormula(validationBefore, { row: 1, col: 1 }),
      movedUp: effectiveDataValidationFormula(validationBefore, { row: 2, col: 1 }),
      outsideColumn: effectiveDataValidationFormula(validationBefore, { row: 1, col: 2 }),
      outsideRange: effectiveDataValidationFormula(validationBefore, { row: 4, col: 3 }),
      cfMovedDown: effectiveConditionalFormatFormula(conditionalBefore, { row: 1, col: 1 }),
      cfMovedUp: effectiveConditionalFormatFormula(conditionalBefore, { row: 2, col: 1 }),
      cfOutsideColumn: effectiveConditionalFormatFormula(conditionalBefore, { row: 1, col: 2 }),
      cfOutsideRange: effectiveConditionalFormatFormula(conditionalBefore, { row: 4, col: 3 }),
    };
    expect(sourceEffective).toEqual({
      movedDown: "=A2>0",
      movedUp: "=A3>0",
      outsideColumn: "=B2>0",
      outsideRange: "=C5>0",
      cfMovedDown: "=A2>0",
      cfMovedUp: "=A3>0",
      cfOutsideColumn: "=B2>0",
      cfOutsideRange: "=C5>0",
    });

    expect(engine.sortRangeByColumn(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    }, 0, "asc")).toBe(true);

    const validationAfter = engine.getDataValidationRules(sheetId);
    const conditionalAfter = engine.createDocumentSnapshot().sheets[sheetId]!.conditionalFormats!;
    expect(validationAfter).toHaveLength(3);
    expect(new Set(validationAfter.map((rule) => rule.id)).size).toBe(3);
    expect(validationAfter.map((rule) => rule.id)).toContain(validationId);
    expect(conditionalAfter).toHaveLength(3);
    expect(new Set(conditionalAfter.map((rule) => rule.id)).size).toBe(3);
    expect(conditionalAfter.map((rule) => rule.id)).toContain(conditionalFormatId);
    expect({
      movedDown: effectiveDataValidationFormula(validationAfter, { row: 3, col: 1 }),
      movedUp: effectiveDataValidationFormula(validationAfter, { row: 1, col: 1 }),
      outsideColumn: effectiveDataValidationFormula(validationAfter, { row: 1, col: 2 }),
      outsideRange: effectiveDataValidationFormula(validationAfter, { row: 4, col: 3 }),
      cfMovedDown: effectiveConditionalFormatFormula(conditionalAfter, { row: 3, col: 1 }),
      cfMovedUp: effectiveConditionalFormatFormula(conditionalAfter, { row: 1, col: 1 }),
      cfOutsideColumn: effectiveConditionalFormatFormula(conditionalAfter, { row: 1, col: 2 }),
      cfOutsideRange: effectiveConditionalFormatFormula(conditionalAfter, { row: 4, col: 3 }),
    }).toEqual({
      movedDown: "=A4>0",
      movedUp: "=A2>0",
      outsideColumn: "=B2>0",
      outsideRange: "=C5>0",
      cfMovedDown: "=A4>0",
      cfMovedUp: "=A2>0",
      cfOutsideColumn: "=B2>0",
      cfOutsideRange: "=C5>0",
    });
  });

  it("reserves split-rule ids before a sort touches borders, cells, metadata, or counters", () => {
    const source = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 8 });
    const sheetId = source.getState().sheetOrder[0]!;
    source.setCellInput(sheetId, 0, 0, "Key");
    ["c", "a", "b"].forEach((value, index) => {
      source.setCellInput(sheetId, index + 1, 0, value);
      source.setCellInput(sheetId, index + 1, 1, String(index + 1));
    });
    patchOwnedBorders(source, sheetId, { row: 1, col: 1 }, 0);
    const ranges: SelectionRange[] = [
      { start: { row: 1, col: 1 }, end: { row: 1, col: 3 } },
      { start: { row: 2, col: 1 }, end: { row: 2, col: 1 } },
      { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
    ];
    expect(source.addConditionalFormatRule(sheetId, {
      ranges,
      condition: { type: "formula", formula: "=A2>0" },
      format: { bold: true },
    })).toBe("cf-1");
    const document = source.createWorkbookDocument();
    document.sheets[sheetId]!.conditionalFormats![0]!.id =
      `cf-${Number.MAX_SAFE_INTEGER - 2}`;
    const engine = new SpreadsheetEngine({ initialDocument: document, persistence: null });
    const before = engine.createWorkbookDocument();

    expect(() => engine.sortRangeByColumn(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    }, 0, "asc")).toThrow(RangeError);
    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      condition: { type: "cellValue", operator: "greaterThan", value: 0 },
      format: { italic: true },
    })).toBe(`cf-${Number.MAX_SAFE_INTEGER - 1}`);
  });

  it("leaves the document and DV counter unchanged when a sort cannot reserve every split id", () => {
    const source = new SpreadsheetEngine({ persistence: null, rows: 10, cols: 8 });
    const sheetId = source.getState().sheetOrder[0]!;
    source.setCellInput(sheetId, 0, 0, "Key");
    ["c", "a", "b"].forEach((value, index) => {
      source.setCellInput(sheetId, index + 1, 0, value);
      source.setCellInput(sheetId, index + 1, 1, String(index + 1));
    });
    patchOwnedBorders(source, sheetId, { row: 1, col: 1 }, 0);
    const ranges: SelectionRange[] = [
      { start: { row: 1, col: 1 }, end: { row: 1, col: 3 } },
      { start: { row: 2, col: 1 }, end: { row: 2, col: 1 } },
      { start: { row: 4, col: 3 }, end: { row: 4, col: 3 } },
    ];
    expect(source.addCustomFormulaDataValidationRule(sheetId, {
      ranges,
      formula: "=A2>0",
      formulaAnchor: { row: 1, col: 1 },
    })).toBe("dv-1");
    const document = source.createWorkbookDocument();
    document.sheets[sheetId]!.dataValidationRules![0]!.id =
      `dv-${Number.MAX_SAFE_INTEGER - 2}`;
    const engine = new SpreadsheetEngine({ initialDocument: document, persistence: null });
    const before = engine.createWorkbookDocument();

    expect(() => engine.sortRangeByColumn(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 3, col: 1 },
    }, 0, "asc")).toThrow(RangeError);
    expect(engine.createWorkbookDocument()).toEqual(before);
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 5, col: 0 }, end: { row: 5, col: 0 } }],
      values: ["yes"],
    })).toBe(`dv-${Number.MAX_SAFE_INTEGER - 1}`);
  });
});
