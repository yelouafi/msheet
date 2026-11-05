import { describe, expect, it } from "vitest";
import type { CellCoord } from "@msheet/core/types";
import { extractFormulaRefs } from "../ref-highlight";
import { createFormulaFunctionRegistry } from "../function-registry";
import { FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";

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
  it("keeps named areas separate while sharing the source occurrence color", () => {
    const areas = [
      {sheet: "Input", cells: [{row: 0, col: 0}, {row: 2, col: 0}]},
      {sheet: "Input", cells: [{row: 9, col: 3}]},
      {sheet: "Other", cells: [{row: 4, col: 1}]},
      {sheet: "Empty", cells: []},
    ];
    for (const formula of ["SUM(Sales)+B2", "SUM(Sales,B2,"]) {
      const refs = extractFormulaRefs(formula, {resolveDefinedName: name => name === "Sales" ? areas : null});
      expect(refs.map(ref => ref.label)).toEqual(["Sales", "Sales", "Sales", "B2"]);
      expect(refs.slice(0, 3).map(ref => ({sheet: ref.sheet, cells: ref.cells}))).toEqual(areas.slice(0, 3));
      expect(new Set(refs.slice(0, 3).map(ref => ref.color)).size).toBe(1);
      expect(refs[3].color).not.toBe(refs[0].color);
      refs[0].cells[0].row = 99;
      expect(areas[0].cells[0].row).toBe(0);
    }
  });

  it("supports multiple structured-reference areas in complete and incomplete formulas", () => {
    const areas = [
      {sheet: "Input", cells: [{row: 1, col: 0}]},
      {sheet: "Input", cells: [{row: 1, col: 2}]},
    ];
    for (const formula of ["SUM(Data[Amount])+A1", "SUM(Data[Amount],A1,"]) {
      const refs = extractFormulaRefs(formula, {resolveStructuredReference: () => areas});
      expect(refs.map(ref => ref.label)).toEqual(["Data[Amount]", "Data[Amount]", "A1"]);
      expect(refs[0]).toMatchObject({start: 4, end: 16, ...areas[0]});
      expect(refs[1]).toMatchObject({start: 4, end: 16, ...areas[1], color: refs[0].color});
      expect(refs[2].color).not.toBe(refs[0].color);
    }
  });

  it("uses the supplied function registry to distinguish lambda bindings from defined names", () => {
    const emptyRegistry = createFormulaFunctionRegistry([], { includeDefaultPacks: false });
    const fullRegistry = createFormulaFunctionRegistry(FULL_PRESET_FORMULA_FUNCTION_PACKS, {
      includeDefaultPacks: false,
    });
    const resolveDefinedName = (name: string) => name === "Sales"
      ? { cells: [{ row: 0, col: 0 }], sheet: "Input" }
      : undefined;
    expect(extractFormulaRefs("LAMBDA(Sales,Sales)", {
      functionRegistry: emptyRegistry, resolveDefinedName,
    }).map((ref) => ref.label)).toEqual(["Sales", "Sales"]);
    expect(extractFormulaRefs("LAMBDA(Sales,Sales)", {
      functionRegistry: fullRegistry, resolveDefinedName,
    })).toEqual([]);
  });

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

it("represents worksheet-sized ranges by corners in complete and incomplete formulas", () => {
  for (const formula of ["SUM(A1:XFD1048576)", "SUM(A1:XFD1048576,"] ) {
    const refs = extractFormulaRefs(formula, {compactRanges: true});
    expect(refs).toHaveLength(1);
    expect(refs[0].label).toBe("A1:XFD1048576");
    expect(refs[0].cells).toEqual([{row: 0, col: 0}, {row: 1048575, col: 16383}]);
  }
  expect(extractFormulaRefs("'Other Sheet'!B2:A1+", {compactRanges: true})[0]).toMatchObject({
    sheet: "Other Sheet", cells: [{row: 0, col: 0}, {row: 1, col: 1}],
  });
  expect(extractFormulaRefs("A1:A1", {compactRanges: true})[0].cells).toEqual([{row: 0, col: 0}]);
  expect(extractFormulaRefs("A1:B2")[0].cells).toHaveLength(4);
});

it("highlights only external references within sequential and nested LET scopes", () => {
  const functionRegistry = createFormulaFunctionRegistry();
  const refs = extractFormulaRefs("LET(x,x,y,x+A1,LET(x,x+1,x)+y+Other!x)", {
    functionRegistry,
    resolveDefinedName: () => ({sheet:"Names",cells:[{row:4,col:4}]}),
  });
  expect(refs.map(ref => ref.label)).toEqual(["x","A1","Other!x"]);
});

it.each(["LET(x,A1,x+", "LET(x,A1,x", "LET(x,A1,LET(y,x,y+"])("keeps lexical highlighting during incomplete LET editing: %s",formula=>{
  const refs=extractFormulaRefs(formula,{functionRegistry:createFormulaFunctionRegistry(),resolveDefinedName:()=>({sheet:"Names",cells:[{row:4,col:4}]})});
  expect(refs.map(ref=>ref.label)).toEqual(["A1"]);
});

it("highlights both expression-range endpoints without replacing a spill reference by a rectangle", () => {
  expect(extractFormulaRefs("=SUM(A1#:C3)")).toEqual([
    {start: 5, end: 7, color: "#4285f4", label: "A1", cells: [{row: 0, col: 0}], sheet: undefined},
    {start: 9, end: 11, color: "#ea4335", label: "C3", cells: [{row: 2, col: 2}], sheet: undefined},
  ]);
});

it("ignores references inside doubled-quote strings and highlights the following reference", () => {
  for (const formula of ['"a""A1\\b"&B2', 'SUM("a""A1\\b",B2,']) {
    const refs = extractFormulaRefs(formula);
    expect(refs).toHaveLength(1);
    expect(refs[0]).toMatchObject({label: "B2", cells: [{row: 1, col: 1}]});
  }
});
