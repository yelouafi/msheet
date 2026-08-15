import { describe, expect, it } from "vitest";
import {
  invalidateTableColumnRefsInFormula,
  qualifyUnqualifiedFormulaReferences,
  renameTableColumnRefsInFormula,
  renameTableRefsInFormula,
  rewriteFormulaReferencesForMove,
  translateFormulaReferences,
} from "../reference-transform";

describe("translateFormulaReferences", () => {
  it("shifts relative cell references and preserves absolute anchors", () => {
    expect(translateFormulaReferences("=A1+$B$2+C$3+$D4", 2, 1)).toBe("=B3+$B$2+D$3+$D6");
  });

  it("shifts ranges and qualified references", () => {
    expect(translateFormulaReferences("=SUM(A1:B2,Sheet2!C3:D4)", 1, 2)).toBe(
      "=SUM(C2:D3,Sheet2!E4:F5)",
    );
  });

  it("turns references that move before row or column zero into #REF!", () => {
    expect(translateFormulaReferences("=A1+B2", -1, 0)).toBe("=#REF!+B1");
    expect(translateFormulaReferences("=A1:B2", 0, -1)).toBe("=#REF!");
  });

  it("qualifies unqualified references while preserving already qualified refs", () => {
    expect(qualifyUnqualifiedFormulaReferences("=SUM(A1:B2,Sheet2!C3:D4)", "Input Data")).toBe(
      "=SUM('Input Data'!A1:B2,Sheet2!C3:D4)",
    );
  });

  it("renames table structured references without touching sheets or bare names", () => {
    expect(
      renameTableRefsInFormula(
        '=SUM(SalesData[Amount],SalesData[[#Totals],[Amount]],SalesData!A1,"SalesData[Amount]",SalesData)',
        "SalesData",
        "Orders",
      ),
    ).toBe('=SUM(Orders[Amount],Orders[[#Totals],[Amount]],SalesData!A1,"SalesData[Amount]",SalesData)');
  });

  it("renames table references case-insensitively", () => {
    expect(renameTableRefsInFormula("=sum(salesdata[Amount])", "SalesData", "Orders")).toBe(
      "=sum(Orders[Amount])",
    );
  });

  it("renames explicit table column structured references", () => {
    expect(renameTableColumnRefsInFormula(
      "=SUM(SalesData[Amount],SalesData[[#Totals],[Amount]],SalesData[[Qty]:[Amount]])",
      {
        tableName: "SalesData",
        oldColumnName: "Amount",
        newColumnName: "Revenue",
      },
    )).toBe("=SUM(SalesData[Revenue],SalesData[[#Totals],[Revenue]],SalesData[[Qty]:[Revenue]])");
  });

  it("renames implicit same-table structured references when requested", () => {
    expect(renameTableColumnRefsInFormula("=SUBTOTAL(109,[Amount])+[@[Amount]]+Other[Amount]", {
      tableName: "SalesData",
      oldColumnName: "Amount",
      newColumnName: "Revenue",
      includeImplicit: true,
    })).toBe("=SUBTOTAL(109,[Revenue])+[@[Revenue]]+Other[Amount]");
  });

  it("invalidates structured references to deleted table columns", () => {
    expect(invalidateTableColumnRefsInFormula(
      "=SUM(SalesData[Amount],SalesData[[#Totals],[Amount]],SalesData[[Qty]:[Amount]],SalesData[Region])",
      {
        tableName: "SalesData",
        columnNames: ["Amount"],
      },
    )).toBe("=SUM(#REF!,#REF!,#REF!,SalesData[Region])");
  });

  it("invalidates implicit same-table structured references when requested", () => {
    expect(invalidateTableColumnRefsInFormula("=SUBTOTAL(109,[Amount])+[@[Amount]]+Other[Amount]", {
      tableName: "SalesData",
      columnNames: ["Amount"],
      includeImplicit: true,
    })).toBe("=SUBTOTAL(109,#REF!)+#REF!+Other[Amount]");
  });

  it("rewrites refs that point into a moved range", () => {
    expect(rewriteFormulaReferencesForMove("=A1+SUM(A1:B1)+C1", {
      sourceSheetName: "Sheet1",
      targetSheetName: "Sheet1",
      referenceHostSheetName: "Sheet1",
      outputHostSheetName: "Sheet1",
      sourceStart: { row: 0, col: 0 },
      sourceEnd: { row: 0, col: 1 },
      targetStart: { row: 2, col: 2 },
    })).toBe("=C3+SUM(C3:D3)+C1");
  });

  it("qualifies old local refs when a moved formula lands on another sheet", () => {
    expect(rewriteFormulaReferencesForMove("=A1+B1+Other!A1", {
      sourceSheetName: "Input Data",
      targetSheetName: "Sheet2",
      referenceHostSheetName: "Input Data",
      outputHostSheetName: "Sheet2",
      sourceStart: { row: 0, col: 1 },
      sourceEnd: { row: 0, col: 1 },
      targetStart: { row: 0, col: 3 },
    })).toBe("='Input Data'!A1+D1+Other!A1");
  });
});
