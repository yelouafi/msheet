import { describe, expect, it } from "vitest";
import {
  getStructuredReferenceOccurrences,
  hasPartialFormulaRangeReferenceForMove,
  invalidateTableColumnRefsInFormula,
  qualifyUnqualifiedFormulaReferences,
  renameTableColumnRefsInFormula,
  renameTableRefsInFormula,
  replaceStructuredReferenceOccurrences,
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

  it("scans structured-reference occurrences once and replaces their complete spans", () => {
    const input = "=T[Removed]+[@[Removed]]+U[[#Data],[Keep]]+[Keep]";
    const occurrences = getStructuredReferenceOccurrences(input);

    expect(occurrences.map((occurrence) => ({
      mode: occurrence.mode,
      source: input.slice(occurrence.span.start, occurrence.span.end),
      tableName: occurrence.reference.tableName,
      area: occurrence.reference.area,
      columns: occurrence.reference.columns,
    }))).toEqual([
      {
        mode: "explicit",
        source: "T[Removed]",
        tableName: "T",
        area: undefined,
        columns: ["Removed"],
      },
      {
        mode: "implicit",
        source: "[@[Removed]]",
        tableName: undefined,
        area: "thisRow",
        columns: ["Removed"],
      },
      {
        mode: "explicit",
        source: "U[[#Data],[Keep]]",
        tableName: "U",
        area: "data",
        columns: ["Keep"],
      },
      {
        mode: "implicit",
        source: "[Keep]",
        tableName: undefined,
        area: undefined,
        columns: ["Keep"],
      },
    ]);
    expect(replaceStructuredReferenceOccurrences(
      input,
      occurrences,
      (occurrence) => occurrence.reference.columns.includes("Removed")
        ? "#REF!"
        : undefined,
    )).toBe("=#REF!+#REF!+U[[#Data],[Keep]]+[Keep]");
  });

  it("invalidates every matching occurrence without disturbing unrelated references", () => {
    expect(invalidateTableColumnRefsInFormula(
      "=T[Removed]+T[[#Data],[Removed]]+[@Removed]+[Keep]+U[Removed]",
      {
        tableName: "T",
        columnNames: ["removed"],
        includeImplicit: true,
      },
    )).toBe("=#REF!+#REF!+#REF!+[Keep]+U[Removed]");
  });

  it("invalidates specifier-only references when the complete table is deleted", () => {
    expect(invalidateTableColumnRefsInFormula(
      "=ROWS(SalesData[#All])+ROWS([#Data])+Other[#Headers]",
      {
        tableName: "SalesData",
        columnNames: ["Amount"],
        includeImplicit: true,
        invalidateEntireTable: true,
      },
    )).toBe("=ROWS(#REF!)+ROWS(#REF!)+Other[#Headers]");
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

  it("classifies only partially intersecting move range tokens as unsafe", () => {
    const options = {
      sourceSheetName: "Sheet1",
      targetSheetName: "Sheet2",
      referenceHostSheetName: "Sheet1",
      outputHostSheetName: "Sheet1",
      sourceStart: { row: 0, col: 0 },
      sourceEnd: { row: 1, col: 1 },
      targetStart: { row: 4, col: 4 },
    };

    expect(hasPartialFormulaRangeReferenceForMove("=SUM(A1:B2)", options))
      .toBe(false);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(C1:D2)", options))
      .toBe(false);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(A1:C2)", options))
      .toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(A1:D4)", options))
      .toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(B2:A1)", options))
      .toBe(false);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(Other!A1:C2)", options))
      .toBe(false);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(Sheet1!A1:C2)", {
      ...options,
      referenceHostSheetName: "Other",
    })).toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM('Input Data'!A1:C2)", {
      ...options,
      sourceSheetName: "Input Data",
      referenceHostSheetName: "Other",
    })).toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove("=SUM(A1:C2)", {
      ...options,
      referenceHostSheetName: "Other",
    })).toBe(false);
  });

  it("classifies repeated-qualified and unproven reference ranges fail-closed", () => {
    const options = {
      sourceSheetName: "Input Data",
      targetSheetName: "Report",
      referenceHostSheetName: "Refs",
      outputHostSheetName: "Refs",
      sourceStart: { row: 0, col: 0 },
      sourceEnd: { row: 1, col: 1 },
      targetStart: { row: 3, col: 3 },
    };

    expect(hasPartialFormulaRangeReferenceForMove(
      "='Input Data'!A1:'Input Data'!C2",
      options,
    )).toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove(
      "='Input Data'!C2:'Input Data'!A1",
      options,
    )).toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove(
      "='Input Data'!A1:Other!B2",
      options,
    )).toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove(
      "='Input Data'!Z1:CHOOSE(1,'Input Data'!A1,'Input Data'!B2)",
      options,
    )).toBe(true);
    expect(hasPartialFormulaRangeReferenceForMove(
      "='Input Data'!B2:'Input Data'!A1",
      options,
    )).toBe(false);
    expect(hasPartialFormulaRangeReferenceForMove(
      "='Input Data'!C1:'Input Data'!D2",
      options,
    )).toBe(false);
  });

  it("rewrites wholly contained repeated-qualified ranges as one range", () => {
    const options = {
      sourceSheetName: "Input Data",
      targetSheetName: "Report",
      referenceHostSheetName: "Refs",
      outputHostSheetName: "Refs",
      sourceStart: { row: 0, col: 0 },
      sourceEnd: { row: 1, col: 1 },
      targetStart: { row: 3, col: 3 },
    };

    expect(rewriteFormulaReferencesForMove(
      "='Input Data'!B2:'Input Data'!A1",
      options,
    )).toBe("=Report!E5:D4");
    expect(rewriteFormulaReferencesForMove(
      "='Input Data'!A1:'Input Data'!C2",
      options,
    )).toBe("='Input Data'!A1:'Input Data'!C2");
    expect(rewriteFormulaReferencesForMove(
      "='Input Data'!A1:Other!B2",
      options,
    )).toBe("='Input Data'!A1:Other!B2");
  });

  it("matches qualified move sheet names case-insensitively and emits canonical targets", () => {
    const options = {
      sourceSheetName: "Input Data",
      targetSheetName: "Report",
      referenceHostSheetName: "Refs",
      outputHostSheetName: "report",
      sourceStart: { row: 0, col: 0 },
      sourceEnd: { row: 1, col: 1 },
      targetStart: { row: 3, col: 3 },
    };

    expect(rewriteFormulaReferencesForMove(
      "='input data'!A1+SUM('INPUT DATA'!A1:B2)",
      options,
    )).toBe("=D4+SUM(D4:E5)");
    expect(rewriteFormulaReferencesForMove(
      "='input data'!B2:'INPUT DATA'!A1",
      options,
    )).toBe("=E5:D4");
  });
});
