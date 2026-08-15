import { describe, expect, it } from "vitest";
import {
  buildFormulaRangeReferenceLabel,
  buildFormulaReferenceLabel,
  insertFormulaReference,
  isFormulaReferenceInput,
  normalizeFormulaReferenceSelection,
  replaceFormulaReference,
  replaceFormulaReferenceEdit,
  startFormulaReferenceEdit,
} from "../reference-editing";
import type { NamedRange, SpreadsheetTable } from "@msheet/core/types";

describe("formula reference editing", () => {
  it("inserts a reference at the cursor and replaces partial refs", () => {
    expect(insertFormulaReference({
      value: "=SUM(",
      label: "A1",
      selectionStart: 5,
    })).toEqual({
      value: "=SUM(A1",
      cursor: 7,
      refStart: 5,
      refLength: 2,
    });

    expect(insertFormulaReference({
      value: "=A",
      label: "A10",
      selectionStart: 2,
    })).toEqual({
      value: "=A10",
      cursor: 4,
      refStart: 1,
      refLength: 3,
    });
  });

  it("upgrades non-formula operand input to a reference formula", () => {
    expect(insertFormulaReference({
      value: "5",
      label: "B1",
      selectionStart: 1,
      ensureFormulaPrefix: true,
      replaceNonFormulaValue: true,
    })).toEqual({
      value: "=B1",
      cursor: 3,
      refStart: 1,
      refLength: 2,
    });
  });

  it("preserves existing formula input while inserting a reference", () => {
    expect(insertFormulaReference({
      value: "=MAX()",
      label: "B2",
      selectionStart: 5,
      ensureFormulaPrefix: true,
    })).toEqual({
      value: "=MAX(B2)",
      cursor: 7,
      refStart: 5,
      refLength: 2,
    });
  });

  it("replaces selected text and preserves typed formula input when adding a prefix", () => {
    expect(insertFormulaReference({
      value: "=SUM(foo)",
      label: "A1",
      selectionStart: 5,
      selectionEnd: 8,
    })).toEqual({
      value: "=SUM(A1)",
      cursor: 7,
      refStart: 5,
      refLength: 2,
    });

    expect(insertFormulaReference({
      value: "SUM(",
      label: "A1",
      selectionStart: 4,
      ensureFormulaPrefix: true,
    })).toEqual({
      value: "=SUM(A1",
      cursor: 7,
      refStart: 5,
      refLength: 2,
    });

    expect(isFormulaReferenceInput(" +A1")).toBe(true);
    expect(isFormulaReferenceInput("A1")).toBe(false);
  });

  it("replaces the active reference span while dragging or moving", () => {
    expect(replaceFormulaReference("=A1+1", "A1:B2", { start: 1, end: 3 })).toEqual({
      value: "=A1:B2+1",
      cursor: 6,
      refStart: 1,
      refLength: 5,
    });
  });

  it("tracks active formula reference state across shared edits", () => {
    const first = startFormulaReferenceEdit({
      value: "=",
      label: "B1",
      selectionStart: 1,
      target: { row: 0, col: 1 },
      sheetId: "sheet-1",
    });
    expect(first).toEqual({
      value: "=B1",
      cursor: 3,
      refStart: 1,
      refLength: 2,
      referenceState: {
        anchor: { row: 0, col: 1 },
        current: { row: 0, col: 1 },
        sheetId: "sheet-1",
        refStart: 1,
        refLength: 2,
      },
    });

    expect(replaceFormulaReferenceEdit({
      value: first.value,
      label: "B1:C2",
      state: first.referenceState,
      current: { row: 1, col: 2 },
    })).toEqual({
      value: "=B1:C2",
      cursor: 6,
      refStart: 1,
      refLength: 5,
      referenceState: {
        anchor: { row: 0, col: 1 },
        current: { row: 1, col: 2 },
        sheetId: "sheet-1",
        refStart: 1,
        refLength: 5,
      },
    });
  });

  it("keeps picked references after an existing formula prefix", () => {
    expect(normalizeFormulaReferenceSelection("=", { start: 0, end: 0 })).toEqual({
      start: 1,
      end: 1,
    });
    expect(normalizeFormulaReferenceSelection("=SUM()", { start: 5, end: 5 })).toEqual({
      start: 5,
      end: 5,
    });
  });

  it("builds named, sheet-qualified, and range labels", () => {
    const namedRanges: Record<string, NamedRange> = {
      REVENUE: {
        name: "Revenue",
        sheetId: "sheet-1",
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      },
    };
    const sheets = {
      "sheet-1": { name: "Sheet1" },
      "sheet-2": { name: "Budget 2026" },
    };

    expect(buildFormulaReferenceLabel(
      { row: 0, col: 0 },
      "sheet-1",
      { sheets, namedRanges, editingSheetId: "sheet-1" },
    )).toBe("Revenue");
    expect(buildFormulaReferenceLabel(
      { row: 1, col: 1 },
      "sheet-2",
      { sheets, namedRanges, editingSheetId: "sheet-1" },
    )).toBe("'Budget 2026'!B2");
    expect(buildFormulaRangeReferenceLabel(
      { row: 0, col: 0 },
      { row: 2, col: 1 },
      "sheet-1",
      { sheets, namedRanges, editingSheetId: "sheet-1" },
    )).toBe("A1:B3");
  });

  it("does not emit a workbook name shadowed on the editing worksheet", () => {
    const namedRanges: Record<string, NamedRange> = {
      RATE: {
        name: "Rate",
        sheetId: "sheet-1",
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
        scope: { kind: "workbook" },
      },
      "worksheet:sheet-2:RATE": {
        name: "Rate",
        sheetId: "sheet-2",
        start: { row: 1, col: 1 },
        end: { row: 1, col: 1 },
        scope: { kind: "worksheet", sheetId: "sheet-2" },
      },
    };
    const context = {
      sheets: {
        "sheet-1": { name: "Sheet1" },
        "sheet-2": { name: "Sheet2" },
      },
      namedRanges,
      editingSheetId: "sheet-2",
    };

    expect(buildFormulaReferenceLabel(
      { row: 0, col: 0 },
      "sheet-1",
      context,
    )).toBe("Sheet1!A1");
    expect(buildFormulaReferenceLabel(
      { row: 1, col: 1 },
      "sheet-2",
      context,
    )).toBe("Rate");
  });

  it("builds structured labels for table current-row and column references", () => {
    const sheets = {
      "sheet-1": { name: "Sheet1" },
    };
    const tables: Record<string, SpreadsheetTable> = {
      table_1: {
        id: "table_1",
        name: "SalesData",
        sheetId: "sheet-1",
        range: {
          start: { row: 0, col: 0 },
          end: { row: 2, col: 2 },
        },
        hasHeaders: true,
        columns: [
          { id: "column_1", name: "Product", index: 0 },
          { id: "column_2", name: "Qty", index: 1 },
          { id: "column_3", name: "Sales Amount", index: 2 },
        ],
      },
    };

    expect(buildFormulaReferenceLabel(
      { row: 1, col: 1 },
      "sheet-1",
      {
        sheets,
        tables,
        editingSheetId: "sheet-1",
        editingCell: { row: 1, col: 2 },
      },
    )).toBe("[@Qty]");
    expect(buildFormulaReferenceLabel(
      { row: 1, col: 2 },
      "sheet-1",
      {
        sheets,
        tables,
        editingSheetId: "sheet-1",
        editingCell: { row: 1, col: 1 },
      },
    )).toBe("[@[Sales Amount]]");
    expect(buildFormulaReferenceLabel(
      { row: 0, col: 1 },
      "sheet-1",
      {
        sheets,
        tables,
        editingSheetId: "sheet-1",
        editingCell: { row: 1, col: 2 },
      },
    )).toBe("[Qty]");
    expect(buildFormulaReferenceLabel(
      { row: 0, col: 1 },
      "sheet-1",
      { sheets, tables, editingSheetId: "sheet-1", editingCell: { row: 5, col: 0 } },
    )).toBe("SalesData[Qty]");
    expect(buildFormulaReferenceLabel(
      { row: 1, col: 1 },
      "sheet-1",
      { sheets, tables, editingSheetId: "sheet-1", editingCell: { row: 5, col: 0 } },
    )).toBe("B2");
    expect(buildFormulaRangeReferenceLabel(
      { row: 1, col: 1 },
      { row: 2, col: 1 },
      "sheet-1",
      {
        sheets,
        tables,
        editingSheetId: "sheet-1",
        editingCell: { row: 1, col: 2 },
      },
    )).toBe("[Qty]");
    expect(buildFormulaRangeReferenceLabel(
      { row: 1, col: 1 },
      { row: 2, col: 1 },
      "sheet-1",
      { sheets, tables, editingSheetId: "sheet-1", editingCell: { row: 5, col: 0 } },
    )).toBe("SalesData[Qty]");
    expect(buildFormulaRangeReferenceLabel(
      { row: 1, col: 1 },
      { row: 1, col: 1 },
      "sheet-1",
      { sheets, tables, editingSheetId: "sheet-1", editingCell: { row: 5, col: 0 } },
    )).toBe("B2:B2");
  });
});
