import { describe, expect, it, vi } from "vitest";
import { createBorderEdgeKey } from "@msheet/core/borders";
import { getSpreadsheetTableBounds } from "@msheet/core/tables";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type {
  CellValue,
  ChartCellReference,
  ChartRangeReference,
  ChartSheetObjectSpec,
} from "@msheet/core/types";
import {
  createPivotRangeSource,
  type PersistedState,
  type PersistenceAdapter,
} from "@msheet/workbook";
import { WorkbookKernel } from "../WorkbookKernel";
import { unsafeGetMutableEngineStateForTest } from "./helpers/unsafe-engine-state";

const SpreadsheetEngine = WorkbookKernel;
type SpreadsheetEngine = WorkbookKernel;

function createEngine(persistence: PersistenceAdapter | null = null): SpreadsheetEngine {
  return new SpreadsheetEngine({ persistence, rows: 20, cols: 10 });
}

function activeSheetId(engine: SpreadsheetEngine): string {
  return engine.getState().sheetOrder[0]!;
}

function value(engine: SpreadsheetEngine, sheetId: string, row: number, col: number) {
  const cellValue = engine.getCellData(sheetId, row, col)?.value ?? null;
  return isNumericValue(cellValue)
    ? numericToApproxNumber(cellValue)
    : cellValue as CellValue;
}

const chartOverflowReferenceSlots: Array<{
  name: string;
  chart: (
    range: ChartRangeReference,
    cell: ChartCellReference,
    safeRange: ChartRangeReference,
  ) => ChartSheetObjectSpec;
}> = [
  {
    name: "source",
    chart: (range) => ({
      source: { kind: "range", orientation: "columns", ...range },
    }),
  },
  { name: "categorySource", chart: (range) => ({ categorySource: range }) },
  {
    name: "series.nameSource",
    chart: (_range, cell, safeRange) => ({
      series: [{ nameSource: cell, valuesSource: safeRange }],
    }),
  },
  {
    name: "series.valuesSource",
    chart: (range) => ({ series: [{ valuesSource: range }] }),
  },
  {
    name: "series.xValuesSource",
    chart: (range, _cell, safeRange) => ({
      series: [{ valuesSource: safeRange, xValuesSource: range }],
    }),
  },
  {
    name: "series.bubbleSizeSource",
    chart: (range, _cell, safeRange) => ({
      series: [{
        valuesSource: safeRange,
        xValuesSource: safeRange,
        bubbleSizeSource: range,
      }],
    }),
  },
  { name: "titleOptions.source", chart: (_range, cell) => ({ titleOptions: { source: cell } }) },
  {
    name: "axes.primaryCategory.title.source",
    chart: (_range, cell) => ({
      axes: { primaryCategory: { title: { source: cell } } },
    }),
  },
  {
    name: "axes.primaryValue.title.source",
    chart: (_range, cell) => ({
      axes: { primaryValue: { title: { source: cell } } },
    }),
  },
  {
    name: "axes.secondaryCategory.title.source",
    chart: (_range, cell) => ({
      axes: { secondaryCategory: { title: { source: cell } } },
    }),
  },
  {
    name: "axes.secondaryValue.title.source",
    chart: (_range, cell) => ({
      axes: { secondaryValue: { title: { source: cell } } },
    }),
  },
];

describe("insert and delete cells", () => {
  it.each([
    ["cell-down", "row", "cell"] as const,
    ["cell-right", "column", "cell"] as const,
    ["whole-row", "row", "whole"] as const,
    ["whole-column", "column", "whole"] as const,
  ])("%s preserves unrelated conditional-format storage order", (_name, axis, path) => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 12, cols: 12 });
    const targetSheetId = engine.getState().sheetOrder[0]!;
    const unrelatedSheetId = engine.addSheet();
    ["first", "second", "third"].forEach((_label, index) => {
      engine.addConditionalFormatRule(unrelatedSheetId, {
        ranges: [{ start: { row: index, col: 0 }, end: { row: index, col: 0 } }],
        condition: { type: "formula", formula: `=${index + 1}>0` },
        format: { bold: true },
      });
    });
    const storedRules = unsafeGetMutableEngineStateForTest(engine)
      .sheets[unrelatedSheetId]!.conditionalFormats!;
    storedRules.forEach((rule, index) => {
      rule.priority = [2, 0, 1][index]!;
    });
    const storedIds = storedRules.map((rule) => rule.id);

    const changed = path === "cell"
      ? engine.insertCells(
          targetSheetId,
          { start: { row: 2, col: 2 }, end: { row: 2, col: 2 } },
          axis === "row" ? "down" : "right",
        )
      : axis === "row"
        ? engine.insertRows(targetSheetId, 2)
        : engine.insertColumns(targetSheetId, 2);

    expect(changed).toBe(true);
    expect(engine.getSheet(unrelatedSheetId)?.conditionalFormats?.map((rule) => rule.id))
      .toEqual(storedIds);
    expect(engine.getSheet(unrelatedSheetId)?.conditionalFormats?.map((rule) => rule.priority))
      .toEqual([2, 0, 1]);
  });

  it.each([
    { shift: "down", edge: { row: 4, col: 1 } },
    { shift: "right", edge: { row: 1, col: 4 } },
  ] as const)(
    "rejects $shift when a durable edge cell would overflow, while allowing a blank edge",
    ({ shift, edge }) => {
      const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const sheetId = activeSheetId(engine);
      expect(engine.setCellInput(sheetId, edge.row, edge.col, "valuable"))
        .toEqual({ ok: true });
      const range = { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } };
      const before = engine.createDocumentSnapshot();
      const revision = engine.getRuntimeRevision();
      const listener = vi.fn();
      engine.subscribe(listener);

      expect(engine.canInsertCells(sheetId, range, shift)).toBe(false);
      expect(engine.insertCells(sheetId, range, shift)).toBe(false);
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.getRuntimeRevision()).toBe(revision);
      expect(listener).not.toHaveBeenCalled();

      const blankEngine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const blankSheetId = activeSheetId(blankEngine);
      expect(blankEngine.canInsertCells(blankSheetId, range, shift)).toBe(true);
      expect(blankEngine.insertCells(blankSheetId, range, shift)).toBe(true);
    },
  );

  it.each(["border", "conditional-format", "data-validation", "named-range"] as const)(
    "rejects insert-cell overflow that would discard edge %s metadata",
    (owner) => {
      const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const sheetId = activeSheetId(engine);
      const edgeRange = { start: { row: 4, col: 1 }, end: { row: 4, col: 1 } };
      if (owner === "border") {
        expect(engine.patchBorderEdges(sheetId, [{
          key: createBorderEdgeKey("horizontal", 5, 1),
          owner: "start",
          style: { color: "#dc2626", width: 1, lineStyle: "solid" },
        }])).toEqual({ ok: true });
      } else if (owner === "conditional-format") {
        expect(engine.addConditionalFormatRule(sheetId, {
          ranges: [edgeRange],
          condition: { type: "text", operator: "contains", value: "x" },
          format: { bold: true },
        })).not.toBeNull();
      } else if (owner === "data-validation") {
        expect(engine.addListDataValidationRule(sheetId, {
          ranges: [edgeRange],
          values: ["x"],
        })).not.toBeNull();
      } else {
        expect(engine.defineNamedRange("EdgeOwner", {
          sheetId,
          start: edgeRange.start,
          end: edgeRange.end,
        })).toBe(true);
      }

      expect(engine.canInsertCells(sheetId, {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
      }, "down")).toBe(false);
    },
  );

  it.each([
    { shift: "down", edge: { row: 4, col: 1 } },
    { shift: "right", edge: { row: 1, col: 4 } },
  ] as const)(
    "rejects $shift overflow that would discard a worksheet editable range",
    ({ shift, edge }) => {
      const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const sheetId = activeSheetId(engine);
      expect(engine.setWorksheetProtection(sheetId, {
        editableRanges: [{
          name: "Edge input",
          ranges: [{ start: edge, end: edge }],
          access: { kind: "open" },
        }],
      })).toBe(true);
      const before = engine.createDocumentSnapshot();
      const revision = engine.getRuntimeRevision();
      const listener = vi.fn();
      engine.subscribe(listener);
      const insertRange = {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
      };

      expect(engine.canInsertCells(sheetId, insertRange, shift)).toBe(false);
      expect(engine.insertCells(sheetId, insertRange, shift)).toBe(false);
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.getRuntimeRevision()).toBe(revision);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it("allows cell insertion with representative explicitly no-op worksheet metadata", () => {
    const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
    const sheetId = activeSheetId(engine);
    engine.addSheet();
    expect(engine.setSheetVisibility(sheetId, "hidden")).toBe(true);
    expect(engine.setSheetGridlinesVisibility(sheetId, false)).toBe(true);
    expect(engine.setSheetTabColor(sheetId, "#123456")).toBe(true);
    engine.setColumnWidth(sheetId, 1, 123);
    engine.setRowHeight(sheetId, 1, 31);
    expect(engine.setWorksheetPrintSettings(sheetId, {
      orientation: "landscape",
      manualRowBreaks: [4],
      repeatRows: { start: 3, end: 4 },
    })).toBe(true);
    expect(engine.setWorksheetProtection(sheetId, {
      permissions: { formatCells: true },
      verifier: { kind: "legacy", hash: "ABCD" },
    })).toBe(true);
    const noOpMetadata = {
      config: { ...engine.getState().config },
      sheetOrder: [...engine.getState().sheetOrder],
      visibility: engine.getSheetVisibility(sheetId),
      showGridlines: engine.getSheetGridlinesVisibility(sheetId),
      tabColor: engine.getSheetTabColor(sheetId),
      columnWidth: engine.getSheet(sheetId)?.columnWidths[1],
      rowHeight: engine.getSheet(sheetId)?.rowHeights[1],
      printSettings: engine.getWorksheetPrintSettings(sheetId),
      protection: engine.getWorksheetProtection(sheetId),
    };

    expect(engine.insertCells(sheetId, {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 1 },
    }, "down")).toBe(true);
    expect({
      config: { ...engine.getState().config },
      sheetOrder: [...engine.getState().sheetOrder],
      visibility: engine.getSheetVisibility(sheetId),
      showGridlines: engine.getSheetGridlinesVisibility(sheetId),
      tabColor: engine.getSheetTabColor(sheetId),
      columnWidth: engine.getSheet(sheetId)?.columnWidths[1],
      rowHeight: engine.getSheet(sheetId)?.rowHeights[1],
      printSettings: engine.getWorksheetPrintSettings(sheetId),
      protection: engine.getWorksheetProtection(sheetId),
    }).toEqual(noOpMetadata);
  });

  it.each(chartOverflowReferenceSlots.flatMap((slot) => ([
    { ...slot, shift: "down" as const, edge: { row: 4, col: 1 } },
    { ...slot, shift: "right" as const, edge: { row: 1, col: 4 } },
  ])))(
    "rejects $shift overflow referenced by externally hosted chart $name",
    ({ shift, edge, chart: createChart }) => {
      const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const targetSheetId = activeSheetId(engine);
      engine.addSheet();
      const chartSheetId = engine.addSheet();
      const rangeReference = {
        sheetId: targetSheetId,
        range: { start: edge, end: edge },
      };
      const cellReference = { sheetId: targetSheetId, cell: edge };
      const safeRange = {
        sheetId: targetSheetId,
        range: {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        },
      };
      const chart = engine.createChartSheetObject(chartSheetId, {
        anchor: { cell: { row: 0, col: 0 } },
        chart: {
          type: "bubble",
          ...createChart(rangeReference, cellReference, safeRange),
        },
      });
      expect(chart).not.toBeNull();
      const before = engine.createDocumentSnapshot();
      const revision = engine.getRuntimeRevision();
      const listener = vi.fn();
      engine.subscribe(listener);
      const insertRange = {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
      };

      expect(engine.canInsertCells(targetSheetId, insertRange, shift)).toBe(false);
      expect(engine.insertCells(targetSheetId, insertRange, shift)).toBe(false);
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.getRuntimeRevision()).toBe(revision);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it.each(([
    "cell",
    "conditional-format",
    "data-validation-custom",
    "data-validation-numeric",
    "named-formula",
    "table-calculated",
    "table-custom-total",
  ] as const).flatMap((owner) => ([
    { owner, shift: "down" as const, edge: { row: 4, col: 1 }, reference: "B5" },
    { owner, shift: "right" as const, edge: { row: 1, col: 4 }, reference: "E2" },
  ])))(
    "rejects $shift overflow invalidating an external $owner formula reference",
    ({ owner, shift, reference }) => {
      const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const targetSheetId = activeSheetId(engine);
      const ownerSheetId = engine.addSheet();
      const formula = `=Sheet1!${reference}`;
      const safeOwnerRange = {
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      };

      if (owner === "cell") {
        expect(engine.setCellInput(ownerSheetId, 0, 0, formula)).toEqual({ ok: true });
      } else if (owner === "conditional-format") {
        expect(engine.addConditionalFormatRule(ownerSheetId, {
          ranges: [safeOwnerRange],
          condition: { type: "formula", formula: `${formula}>0` },
          format: { bold: true },
        })).not.toBeNull();
      } else if (owner === "data-validation-custom") {
        expect(engine.addCustomFormulaDataValidationRule(ownerSheetId, {
          ranges: [safeOwnerRange],
          formula: `${formula}>0`,
        })).not.toBeNull();
      } else if (owner === "data-validation-numeric") {
        expect(engine.addNumericDataValidationRule(ownerSheetId, {
          ranges: [safeOwnerRange],
          mode: "wholeNumber",
          operator: "greaterThan",
          operand: { kind: "formula", formula },
        })).not.toBeNull();
      } else if (owner === "named-formula") {
        expect(engine.defineNamedFormula("OverflowFormula", {
          refersTo: formula,
          baseSheetId: ownerSheetId,
        })).toBe(true);
      } else {
        expect(engine.setCellInput(ownerSheetId, 0, 0, "Header")).toEqual({ ok: true });
        const table = engine.createTableFromRange(ownerSheetId, {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 1, col: 0 },
        });
        expect(table).not.toBeNull();
        const column = unsafeGetMutableEngineStateForTest(engine).tables[table!.id]!.columns[0]!;
        if (owner === "table-calculated") {
          column.calculatedFormula = formula;
        } else {
          column.total = { function: "sum", customFormula: formula };
        }
      }

      const before = engine.createDocumentSnapshot();
      const revision = engine.getRuntimeRevision();
      const listener = vi.fn();
      engine.subscribe(listener);
      const insertRange = {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
      };

      expect(engine.canInsertCells(targetSheetId, insertRange, shift)).toBe(false);
      expect(engine.insertCells(targetSheetId, insertRange, shift)).toBe(false);
      expect(engine.createDocumentSnapshot()).toEqual(before);
      expect(engine.getRuntimeRevision()).toBe(revision);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it.each(["down", "right"] as const)(
    "does not reject $shift for an unrelated pre-existing #REF! formula",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 5, persistence: null, rows: 5 });
      const targetSheetId = activeSheetId(engine);
      const ownerSheetId = engine.addSheet();
      expect(engine.setCellInput(ownerSheetId, 0, 0, "=#REF!+Sheet1!A1"))
        .toEqual({ ok: true });
      const insertRange = {
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
      };

      expect(engine.canInsertCells(targetSheetId, insertRange, shift)).toBe(true);
      expect(engine.insertCells(targetSheetId, insertRange, shift)).toBe(true);
      expect(engine.getCellData(ownerSheetId, 0, 0)?.input).toBe("=#REF!+Sheet1!A1");
    },
  );

  it("bounds cell and whole-axis shifts to each worksheet's visible grid", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 2, cols: 2 });
    const expandedSheetId = activeSheetId(engine);
    const rowSheetId = engine.addSheet();
    const columnSheetId = engine.addSheet();
    expect(engine.ensureSheetGridSize(expandedSheetId, 5, 5)).toBe(true);
    expect(engine.getState().config).toEqual({ rows: 5, cols: 5 });
    expect(engine.getSheetGridSize(rowSheetId)).toEqual({ rows: 2, cols: 2 });

    engine.setCellInput(rowSheetId, 1, 0, "row edge");
    expect(engine.canInsertCells(rowSheetId, {
      start: { row: 2, col: 0 },
      end: { row: 2, col: 0 },
    }, "down")).toBe(false);
    expect(engine.canInsertCells(rowSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(false);
    expect(engine.insertCells(rowSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(false);
    expect(engine.getCellData(rowSheetId, 1, 0)?.input).toBe("row edge");
    engine.setCellInput(rowSheetId, 1, 0, "whole-row edge");
    expect(engine.insertRows(rowSheetId, 0)).toBe(true);
    expect(engine.getSheet(rowSheetId)?.cells["2,0"]).toBeUndefined();
    expect(engine.insertRows(rowSheetId, 2)).toBe(false);
    expect(engine.deleteRows(rowSheetId, 2)).toBe(false);

    engine.setCellInput(columnSheetId, 0, 1, "column edge");
    expect(engine.canInsertCells(columnSheetId, {
      start: { row: 0, col: 2 },
      end: { row: 0, col: 2 },
    }, "right")).toBe(false);
    expect(engine.canInsertCells(columnSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "right")).toBe(false);
    expect(engine.insertCells(columnSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "right")).toBe(false);
    expect(engine.getCellData(columnSheetId, 0, 1)?.input).toBe("column edge");
    engine.setCellInput(columnSheetId, 0, 1, "whole-column edge");
    expect(engine.insertColumns(columnSheetId, 0)).toBe(true);
    expect(engine.getSheet(columnSheetId)?.cells["0,2"]).toBeUndefined();
    expect(engine.insertColumns(columnSheetId, 2)).toBe(false);
    expect(engine.deleteColumns(columnSheetId, 2)).toBe(false);
  });

  it("inserts blank cells down and rewrites same-sheet and cross-sheet references", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    const otherSheetId = engine.addSheet();
    expect(engine.renameSheet(otherSheetId, "Summary")).toBe(true);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    engine.setCellInput(sheetId, 0, 1, "fixed");
    engine.setCellInput(sheetId, 0, 3, "=A1+$A$2");
    engine.setCellInput(sheetId, 1, 3, "=SUM(A1:B2)");
    engine.setCellInput(otherSheetId, 0, 0, "=Sheet1!A1");

    expect(engine.canInsertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(true);
    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(true);

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(value(engine, sheetId, 1, 0)).toBe(10);
    expect(value(engine, sheetId, 2, 0)).toBe(20);
    expect(value(engine, sheetId, 0, 1)).toBe("fixed");
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=A2+$A$3");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=SUM(A1:B3)");
    expect(engine.getCellData(otherSheetId, 0, 0)?.input).toBe("=Sheet1!A2");
  });

  it("deletes cells left, keeps other rows fixed, and invalidates removed references", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "A");
    engine.setCellInput(sheetId, 0, 1, "B");
    engine.setCellInput(sheetId, 0, 2, "C");
    engine.setCellInput(sheetId, 1, 0, "unchanged");
    engine.setCellInput(sheetId, 2, 0, "=B1");
    engine.setCellInput(sheetId, 2, 1, "=C1");

    expect(engine.deleteCells(sheetId, {
      start: { row: 0, col: 1 },
      end: { row: 0, col: 1 },
    }, "left")).toBe(true);

    expect(value(engine, sheetId, 0, 0)).toBe("A");
    expect(value(engine, sheetId, 0, 1)).toBe("C");
    expect(engine.getCellData(sheetId, 0, 2)).toBeUndefined();
    expect(value(engine, sheetId, 1, 0)).toBe("unchanged");
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=#REF!");
    expect(engine.getCellData(sheetId, 2, 1)?.input).toBe("=B1");
  });

  it("inserts right and deletes up without moving cells outside the selected lanes", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 0, 1, "B1");
    engine.setCellInput(sheetId, 1, 1, "B2");
    engine.setCellInput(sheetId, 2, 1, "fixed row");
    engine.setCellInput(sheetId, 3, 0, "=B1");

    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 1 },
      end: { row: 1, col: 1 },
    }, "right")).toBe(true);
    expect(engine.getCellData(sheetId, 0, 1)).toBeUndefined();
    expect(value(engine, sheetId, 0, 2)).toBe("B1");
    expect(value(engine, sheetId, 1, 2)).toBe("B2");
    expect(value(engine, sheetId, 2, 1)).toBe("fixed row");
    expect(engine.getCellData(sheetId, 3, 0)?.input).toBe("=C1");

    engine.setCellInput(sheetId, 5, 0, "remove");
    engine.setCellInput(sheetId, 6, 0, "move up");
    engine.setCellInput(sheetId, 6, 1, "fixed column");
    expect(engine.deleteCells(sheetId, {
      start: { row: 5, col: 0 },
      end: { row: 5, col: 0 },
    }, "up")).toBe(true);
    expect(value(engine, sheetId, 5, 0)).toBe("move up");
    expect(value(engine, sheetId, 6, 1)).toBe("fixed column");
  });

  it("moves a fully contained table right and back left", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 2, 2, "Name");
    engine.setCellInput(sheetId, 2, 3, "Value");
    engine.setCellInput(sheetId, 3, 2, "Tea");
    engine.setCellInput(sheetId, 3, 3, "2");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 4, col: 3 },
    });
    expect(table).not.toBeNull();
    const lane = {
      start: { row: 2, col: 0 },
      end: { row: 4, col: 0 },
    };

    expect(engine.insertCells(sheetId, lane, "right")).toBe(true);
    expect(getSpreadsheetTableBounds(engine.getTable(table!.id)!)).toEqual({
      topLeft: { row: 2, col: 3 },
      bottomRight: { row: 4, col: 4 },
    });
    expect(engine.deleteCells(sheetId, lane, "left")).toBe(true);
    expect(getSpreadsheetTableBounds(engine.getTable(table!.id)!)).toEqual({
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 4, col: 3 },
    });
  });

  it("moves formatting, borders, validation, conditional formats, merges, tables, and names", () => {
    let persisted: PersistedState | null = null;
    const persistence: PersistenceAdapter = {
      load: () => persisted,
      save: vi.fn((state) => {
        persisted = JSON.parse(JSON.stringify(state)) as PersistedState;
      }),
    };
    const engine = createEngine(persistence);
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 1, 0, "Styled");
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bold: true, bgColor: "#fee2e2" });
    engine.patchBorderEdges(sheetId, [{
      key: createBorderEdgeKey("horizontal", 2, 0),
      owner: "start",
      style: { color: "#dc2626", width: 2, lineStyle: "solid" },
    }]);
    engine.addListDataValidationRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 1 } }],
      values: ["Styled", "Other"],
    });
    engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 1 } }],
      condition: { type: "text", operator: "contains", value: "Style" },
      format: { textColor: "#dc2626" },
    });
    expect(engine.defineNamedRange("Shifted", {
      sheetId,
      start: { row: 1, col: 0 },
      end: { row: 1, col: 1 },
    })).toBe(true);

    engine.setCellInput(sheetId, 3, 0, "Name");
    engine.setCellInput(sheetId, 3, 1, "Value");
    engine.setCellInput(sheetId, 4, 0, "Tea");
    engine.setCellInput(sheetId, 4, 1, "2");
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 3, col: 0 },
      bottomRight: { row: 5, col: 1 },
    });
    expect(table).not.toBeNull();
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 7, col: 0 },
      bottomRight: { row: 7, col: 1 },
    })).toMatchObject({ ok: true, changed: true });

    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }, "down")).toBe(true);

    expect(engine.getCellData(sheetId, 2, 0)?.format).toEqual({
      bold: true,
      bgColor: "#fee2e2",
    });
    expect(engine.getState().sheets[sheetId]!.borderEdges[
      createBorderEdgeKey("horizontal", 3, 0)
    ]).toBeDefined();
    expect(engine.getDataValidationRule(sheetId, { row: 2, col: 0 })).toBeDefined();
    expect(engine.getState().sheets[sheetId]!.conditionalFormats?.[0]?.ranges).toEqual([{
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    }]);
    expect(engine.getState().namedRanges.SHIFTED).toMatchObject({
      start: { row: 2, col: 0 },
      end: { row: 2, col: 1 },
    });
    expect(getSpreadsheetTableBounds(engine.getTable(table!.id)!)).toEqual({
      topLeft: { row: 4, col: 0 },
      bottomRight: { row: 6, col: 1 },
    });
    expect(engine.getMergeInfo(sheetId, { row: 8, col: 0 })?.region).toEqual({
      start: { row: 8, col: 0 },
      end: { row: 8, col: 1 },
    });

    const restored = createEngine(persistence);
    const restoredSheetId = activeSheetId(restored);
    expect(restored.getCellData(restoredSheetId, 2, 0)?.format?.bold).toBe(true);
    expect(restored.getState().namedRanges.SHIFTED?.start).toEqual({ row: 2, col: 0 });
    expect(getSpreadsheetTableBounds(restored.getTable(table!.id)!)).toEqual({
      topLeft: { row: 4, col: 0 },
      bottomRight: { row: 6, col: 1 },
    });
  });

  it("rewrites chart, filter, and formula-bearing rule references", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    const chartSheetId = engine.addSheet();
    engine.setCellInput(sheetId, 0, 0, "Status");
    engine.setCellInput(sheetId, 1, 0, "Keep");
    engine.setCellInput(sheetId, 2, 0, "Drop");
    engine.setCellInput(sheetId, 0, 1, "Amount");
    engine.setCellInput(sheetId, 1, 1, "10");
    engine.setCellInput(sheetId, 2, 1, "20");
    expect(engine.applyRangeFilter(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    }, { 0: { type: "equals", value: "Keep" } })).toBe(true);

    const chart = engine.createChartSheetObject(chartSheetId, {
      anchor: { cell: { row: 0, col: 0 } },
      chart: {
        source: {
          kind: "range",
          orientation: "columns",
          sheetId,
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
        },
      },
    });
    expect(chart).not.toBeNull();
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
      condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=A2" },
      },
      format: { bold: true },
    })).toBeTruthy();
    expect(engine.addNumericDataValidationRule(sheetId, {
      ranges: [{ start: { row: 0, col: 4 }, end: { row: 0, col: 4 } }],
      mode: "wholeNumber",
      operator: "greaterThan",
      operand: "=A2",
      allowBlank: true,
    })).toBeTruthy();

    expect(engine.insertCells(sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }, "down")).toBe(true);

    expect(engine.getSheet(sheetId)?.filters?.range).toEqual({
      start: { row: 1, col: 0 },
      end: { row: 3, col: 1 },
    });
    expect(engine.getSheetObject(chart!.id)?.chart?.source).toMatchObject({
      range: { start: { row: 1, col: 0 }, end: { row: 3, col: 1 } },
    });
    expect(engine.getSheet(sheetId)?.conditionalFormats?.[0]?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=A3" },
    });
    expect(engine.getSheet(sheetId)?.dataValidationRules?.[0]?.condition).toMatchObject({
      kind: "number",
      operand: { kind: "formula", formula: "=A3" },
    });
  });

  it("transforms PivotTable sources and generated regions without allowing partial tears", () => {
    const engine = createEngine();
    const sourceSheetId = activeSheetId(engine);
    const reportSheetId = engine.addSheet();
    [
      ["Region", "Sales"],
      ["East", "10"],
      ["West", "20"],
    ].forEach((inputs, row) => {
      inputs.forEach((input, col) => engine.setCellInput(sourceSheetId, row, col, input));
    });
    const sourceId = "cell-shift-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
      sheetId: sourceSheetId,
    }))).not.toBeNull();
    const created = engine.createPivotTable({
      anchor: { row: 2, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId: reportSheetId,
      sourceId,
    });
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    const pivotRegion = engine.getPivotTableResultState(created.pivotTable.id)?.region?.range;
    expect(pivotRegion).toBeDefined();
    expect(pivotRegion!.end.row).toBeGreaterThan(pivotRegion!.start.row);
    expect(pivotRegion!.end.col).toBeGreaterThan(pivotRegion!.start.col);
    const protectedRow = pivotRegion!.start.row + 1;
    const protectedCol = pivotRegion!.start.col + 1;
    expect(engine.canInsertRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.canDeleteRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.canInsertColumns(reportSheetId, protectedCol)).toBe(false);
    expect(engine.canDeleteColumns(reportSheetId, protectedCol)).toBe(false);
    expect(engine.insertRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.deleteRows(reportSheetId, protectedRow)).toBe(false);
    expect(engine.insertColumns(reportSheetId, protectedCol)).toBe(false);
    expect(engine.deleteColumns(reportSheetId, protectedCol)).toBe(false);

    expect(engine.canInsertCells(sourceSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    }, "down")).toBe(false);
    expect(engine.insertCells(sourceSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 1 },
    }, "down")).toBe(true);
    expect(engine.getPivotSource(sourceId)).toMatchObject({
      range: { start: { row: 1, col: 0 }, end: { row: 3, col: 1 } },
    });

    expect(engine.insertCells(reportSheetId, {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 9 },
    }, "down")).toBe(true);
    expect(engine.getPivotTable(created.pivotTable.id)?.anchor).toEqual({
      row: 3,
      col: 0,
    });
  });

  it("rejects shifts that would tear a merge or table across the lane", () => {
    const engine = createEngine();
    const sheetId = activeSheetId(engine);
    engine.setCellInput(sheetId, 0, 0, "Name");
    engine.setCellInput(sheetId, 0, 1, "Value");
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 2, col: 1 },
    })).not.toBeNull();

    const range = {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    };
    expect(engine.canInsertCells(sheetId, range, "down")).toBe(false);
    expect(engine.insertCells(sheetId, range, "down")).toBe(false);
    expect(value(engine, sheetId, 0, 0)).toBe("Name");
  });
});
