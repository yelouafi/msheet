import { describe, expect, it } from "vitest";
import type { CellCoord } from "@msheet/core/types";
import { extractFormulaRefs } from "../ref-highlight";

function cellsForRange(start: CellCoord, end: CellCoord = start): CellCoord[] {
  const cells: CellCoord[] = [];
  const minRow = Math.min(start.row, end.row);
  const maxRow = Math.max(start.row, end.row);
  const minCol = Math.min(start.col, end.col);
  const maxCol = Math.max(start.col, end.col);

  for (let row = minRow; row <= maxRow; row += 1) {
    for (let col = minCol; col <= maxCol; col += 1) {
      cells.push({ row, col });
    }
  }

  return cells;
}

function extract(formula: string) {
  return extractFormulaRefs(formula, {
    resolveDefinedName(name) {
      switch (name.trim().toUpperCase()) {
        case "REVENUE":
          return {
            cells: cellsForRange({ row: 0, col: 0 }),
            sheet: "Sheet1",
          };
        case "SALES":
          return {
            cells: cellsForRange({ row: 1, col: 0 }, { row: 2, col: 0 }),
            sheet: "Input",
          };
        default:
          return undefined;
      }
    },
  });
}

describe("extractFormulaRefs", () => {
  it("resolves workbook-scoped named cells into highlightable refs", () => {
    const refs = extract("Revenue*2");

    expect(refs).toHaveLength(1);
    expect(refs[0]).toMatchObject({
      label: "Revenue",
      sheet: "Sheet1",
      cells: [{ row: 0, col: 0 }],
    });
  });

  it("resolves workbook-scoped named ranges in incomplete formulas", () => {
    const refs = extract("SUM(Sales");

    expect(refs).toHaveLength(1);
    expect(refs[0]).toMatchObject({
      label: "Sales",
      sheet: "Input",
      cells: [
        { row: 1, col: 0 },
        { row: 2, col: 0 },
      ],
    });
  });

  it("does not treat lambda parameters as workbook-scoped named refs", () => {
    const refs = extract("MAP(A1:A2,LAMBDA(Sales,Sales*2))");

    expect(refs).toHaveLength(1);
    expect(refs[0]).toMatchObject({
      label: "A1:A2",
      sheet: undefined,
      cells: [
        { row: 0, col: 0 },
        { row: 1, col: 0 },
      ],
    });
  });

  it("resolves structured references into highlightable refs", () => {
    const refs = extractFormulaRefs("[@Qty]+SUM(SalesData[Amount]", {
      resolveStructuredReference(reference) {
        if (reference.tableName === "SalesData") {
          return {
            cells: cellsForRange({ row: 1, col: 2 }, { row: 3, col: 2 }),
            sheet: "Sheet1",
          };
        }

        return {
          cells: cellsForRange({ row: 2, col: 1 }),
          sheet: "Sheet1",
        };
      },
    });

    expect(refs).toHaveLength(2);
    expect(refs[0]).toMatchObject({
      label: "[@Qty]",
      sheet: "Sheet1",
      cells: [{ row: 2, col: 1 }],
    });
    expect(refs[1]).toMatchObject({
      label: "SalesData[Amount]",
      sheet: "Sheet1",
      cells: [
        { row: 1, col: 2 },
        { row: 2, col: 2 },
        { row: 3, col: 2 },
      ],
    });
  });
});
