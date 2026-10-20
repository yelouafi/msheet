import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

// Excel 16.114, formula2 and saved XLSX probes, 2026-10-20. Formula anchors
// (including scalar/error/blocked formulas) support #; literals/children do not.
const at = (address: string) => ({row: Number(address.slice(1)) - 1, col: address.charCodeAt(0) - 65});
const write = (values: Record<string, string>, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "cells.write", sheetId, writes: Object.entries(values).map(([address, input]) => ({...at(address), input}))});
const number = (value: number) => ({kind: "number", value});
const error = (type: string) => ({kind: "error", type});

it.each([false, true])("tracks live extent and recovery with reverse authoring = %s", async reverse => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const values = () => Object.fromEntries(["A1", "A2", "A3", "D1", "E1", "G1", "G2", "G3", "J1", "K1", "L1", "M1"].map(address =>
    [address, runtime.snapshot().cell("sheet-1", at(address))?.value ?? null]));
  const consistent = () => {
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    loaded.runtime.dispose();
  };
  const commit = async (cells: Record<string, string>) => {
    const outcome = await runtime.execute(write(cells)); expect(outcome.status).toBe("committed"); consistent();
    return outcome;
  };
  try {
    const source = {C1: "2", A1: "=SEQUENCE(C1)"};
    const reports = {D1: "=SUM(A1#)", E1: "=ROWS(A1#)", G1: "=FILTER(A1#,A1#>0)*10",
      J1: "=SUM(G1#)", K1: "=IF(TRUE,ROWS(A1#),1/0)", L1: "=LET(x,A1#,SUM(x))", M1: "=SUM(A2#)"};
    for (const cells of reverse ? [reports, source] : [source, reports]) await commit(cells);
    expect(values()).toMatchObject({A1: number(1), A2: number(2), A3: null, D1: number(3), E1: number(2), G2: number(20), J1: number(30), M1: error("#REF!")});
    await commit({C1: "3"});
    expect(values()).toMatchObject({A1: number(1), A3: number(3), D1: number(6), E1: number(3), G3: number(30), J1: number(60), K1: number(3), L1: number(6)});
    await commit({C1: "1"});
    expect(values()).toMatchObject({A1: number(1), A2: null, A3: null, D1: number(1), E1: number(1), G2: null, G3: null, J1: number(10)});
    await commit({A3: "blocked", C1: "3"});
    expect(values()).toMatchObject({A1: error("#SPILL!"), D1: error("#SPILL!"), E1: number(1), J1: error("#SPILL!"), K1: number(1)});
    await commit({A3: ""});
    expect(values()).toMatchObject({A1: number(1), A3: number(3), D1: number(6), E1: number(3), J1: number(60)});
    await commit({A1: "=1"});
    expect(values()).toMatchObject({A1: number(1), A2: null, D1: number(1), E1: number(1), J1: number(10)});
    await commit({A1: "1"});
    expect(values()).toMatchObject({D1: error("#REF!"), E1: error("#REF!"), J1: error("#REF!")});
    await commit({A1: ""});
    expect(values()).toMatchObject({D1: error("#REF!"), E1: error("#REF!")});
    const before = runtime.snapshot().document();
    const result = await commit({A1: "=SEQUENCE(C1)"});
    expect(values()).toMatchObject({D1: number(6), E1: number(3), J1: number(60)});
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after); consistent();
  } finally {runtime.dispose();}
});

it("preserves reference consumers, IF/LET identity, compositions and error shapes", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute(write({A1: "=SEQUENCE(2)", C1: "TRUE", D1: "=ISREF(A1#)", E1: "=ROW(INDEX(A1#,2,1))",
      F1: "=SUM(IF(C1,A1,1/0)#)", G1: "=LET(x,A1,SUM(x#))", H1: "=SUM(LET(x,A1,x)#)", I1: "=SUM(IF(FALSE,A1,7)#)",
      J1: "=ROWS(INDEX(A1#,1,1)#)", K1: "=SUM(A1#:A3)", L1: "=SUM(A1:A2#)", M1: "=SUM((A1:A1)#)",
      N1: "=-A1#", O1: "=A1#%", P1: "=ROWS(OFFSET(A1,0,0)#)", Q1: "=SUM(A1##)", R1: "=LET(x,A1#,ISREF(x))", S1: "=SUM(LAMBDA(x,x)(A1)#)"}))).status).toBe("committed");
    const cell = (address: string) => runtime.snapshot().cell("sheet-1", at(address))?.value;
    expect(["D1", "E1", "F1", "G1", "H1", "I1", "J1", "K1", "L1", "M1", "N1", "N2", "O1", "O2", "P1", "Q1", "R1", "S1"].map(cell))
      .toEqual([true, number(2), number(3), number(3), number(3), error("#VALUE!"), number(2), number(3), error("#REF!"), number(3), number(-1), number(-2), number(0.01), number(0.02), number(2), error("#REF!"), true, number(3)]);
    expect((await runtime.execute(write({A1: "=IF(SEQUENCE(2)>0,1/0,1)", D1: "=ROWS(A1#)", E1: "=SUM(A1#)", F1: "=ISREF(A1#)"}))).status).toBe("committed");
    expect([cell("D1"), cell("E1"), cell("F1")]).toEqual([number(2), error("#DIV/0!"), true]);
    expect((await runtime.execute(write({A1: "=1/0"}))).status).toBe("committed");
    expect([cell("D1"), cell("E1"), cell("F1")]).toEqual([number(1), error("#DIV/0!"), true]);
    expect((await runtime.execute(write({A1: "#N/A"}))).status).toBe("committed");
    expect([cell("D1"), cell("E1"), cell("F1")]).toEqual([error("#REF!"), error("#REF!"), false]);
  } finally {runtime.dispose();}
});

it("returns live two-dimensional references and retains cross-sheet colon qualification semantics", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute(write({A1: "=SEQUENCE(2,2)", D1: "=SUM(A1#)", E1: "=ROWS(A1#)", F1: "=COLUMNS(A1#)",
      G1: "=INDEX(A1#,2,2)", H1: "=SUM((A1:B1)#)", I1: "=SUM((A1,A2)#)"}))).status).toBe("committed");
    expect([3, 4, 5, 6, 7, 8].map(col => runtime.snapshot().cell("sheet-1", {row: 0, col})?.value))
      .toEqual([number(10), number(2), number(2), number(4), error("#REF!"), error("#REF!")]);
    expect((await runtime.execute({kind: "sheet.create", name: "Report"})).status).toBe("committed");
    expect((await runtime.execute(write({A3: "100", D1: "=SUM(Sheet1!A1#:A3)", E1: "=SUM(Sheet1!A1:A1#)"}, "sheet-2"))).status).toBe("committed");
    // Excel 16.114: # makes the first endpoint an expression; bare A3 is
    // local to Report. The compact Sheet1!A1:A1 range inherits Sheet1.
    expect([3, 4].map(col => runtime.snapshot().cell("sheet-2", {row: 0, col})?.value)).toEqual([error("#VALUE!"), number(10)]);
  } finally {runtime.dispose();}
});

it("propagates reference-consumer errors rather than masking them as VALUE", async () => {
  // Excel 16.114, 2026-10-20: these are also recovery errors from # operands.
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute(write({D1: "=ROWS(MissingName)", E1: "=ROWS(#REF!)", F1: "=ROWS(1/0)", G1: "=COLUMNS(MissingName)"}))).status).toBe("committed");
    expect([3, 4, 5, 6].map(col => runtime.snapshot().cell("sheet-1", {row: 0, col})?.value))
      .toMatchObject([error("#NAME?"), error("#REF!"), error("#DIV/0!"), error("#NAME?")]);
  } finally {runtime.dispose();}
});
