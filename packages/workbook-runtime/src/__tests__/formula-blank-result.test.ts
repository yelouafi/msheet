import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import type {FormulaResult} from "@msheet/formula/reference-value";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1", options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const zero = {kind: "number", value: 0};
const scalarFormulas = [
  '=A1', '=A1:A1', '=HYPERLINK("http://x",A1)', '=INDIRECT("A1")', '=OFFSET(A1,0,0)',
  '=INDEX(A1:A3,2)', '=IF(FALSE,1,A1)', '=IFERROR(A1,1)', '=XLOOKUP(1,{1},A1:A1)',
  '=LET(x,A1,x)', '=IF({TRUE},A1)',
];
const consumerFormulas = ['=ISBLANK(G1)', '=COUNTA(G1)', '=COUNTBLANK(G1)', '=COUNT(G1)',
  // Cross-type comparison is deferred.
  '=CONCATENATE("<",G1,">")', '=LEN(G1)', '=COUNTA(D1#)'];
const writes = [
  {row: 0, col: 1, input: "t"},
  ...scalarFormulas.map((input, row) => ({row, col: 6, input})),
  ...scalarFormulas.map((_, row) => ({row, col: 7, input: `=ISNUMBER(G${row + 1})`})),
  ...consumerFormulas.map((input, row) => ({row, col: 9, input})),
  {row: 0, col: 3, input: '=A1:A3'},
  {row: 5, col: 3, input: '=CHOOSE({1;2},A1,B1)'},
  {row: 9, col: 3, input: '=IF({TRUE;TRUE},A1:A2)'},
  {row: 12, col: 6, input: '=CONCATENATE("<",A1,">")'},
  {row: 13, col: 6, input: '=LET(x,A1,ISBLANK(x))'},
];
function value(runtime: WorkbookRuntime, row: number, col: number) {
  return runtime.snapshot().cell(sheetId, {row, col})?.value;
}
function expectBlankResults(runtime: WorkbookRuntime) {
  expect(scalarFormulas).toHaveLength(11);
  expect(scalarFormulas.map((_, row) => value(runtime, row, 6))).toEqual([
    zero, zero, zero, zero, zero, zero, zero, zero, zero, zero, zero,
  ]);
  expect(scalarFormulas.map((_, row) => value(runtime, row, 7))).toEqual([
    true, true, true, true, true, true, true, true, true, true, true,
  ]);
  expect([0, 1, 2, 5, 6, 9, 10].map(row => value(runtime, row, 3))).toEqual([
    zero, zero, zero, zero, "t", zero, zero,
  ]);
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({kind: "anchor", height: 3, width: 1});
  expect(runtime.snapshot().cell(sheetId, {row: 5, col: 3})?.spill).toEqual({kind: "anchor", height: 2, width: 1});
  expect(runtime.snapshot().cell(sheetId, {row: 9, col: 3})?.spill).toEqual({kind: "anchor", height: 2, width: 1});
  expect(consumerFormulas).toHaveLength(7);
  expect(consumerFormulas.map((_, row) => value(runtime, row, 9))).toEqual([
    false, {kind: "number", value: 1}, zero, {kind: "number", value: 1}, "<0>",
    {kind: "number", value: 1}, {kind: "number", value: 3},
  ]);
  expect(value(runtime, 12, 6)).toBe("<>");
  expect(value(runtime, 13, 6)).toBe(true);
  expect(runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.formulaHyperlinkTarget).toBe("http://x");
}

it("normalizes final blanks after formula writes, reference writes and clears while arguments stay blank", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    expectBlankResults(runtime);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]})).status).toBe("committed");
    expect(value(runtime, 0, 6)).toEqual({kind: "number", value: 5});
    expect(value(runtime, 0, 3)).toEqual({kind: "number", value: 5});
    expect(value(runtime, 5, 3)).toEqual({kind: "number", value: 5});
    expect(value(runtime, 9, 3)).toEqual({kind: "number", value: 5});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: ""}]})).status).toBe("committed");
    expectBlankResults(runtime);
  } finally {runtime.dispose();}
});

it("reconstructs blank formula results as zero and round trips native results with strict agreement", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {...options, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expectBlankResults(loaded.runtime);
      expect(loaded.report).toMatchObject({changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0, resourceErrors: 0, samples: []});
      expect(loaded.runtime.snapshot().document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("rejects exactly one saved null formula result in strict mode and recomputes it as zero", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 6, input: "=A1"}]});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(document.results.cells[sheetId]).toHaveLength(1);
    document.results.cells[sheetId][0].data.value = null;
    const strict = loadWorkbookRuntime(document, {...options, resultAgreement: "strict"}, error => {throw error;});
    expect(strict).toEqual({status: "rejected", code: "invalidDocument", message: "Saved results disagree with recalculation: 1 cell result(s)."});
    const loaded = loadWorkbookRuntime(document, {...options, resultAgreement: "recompute"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.report).toMatchObject({changedCells: 1, samples: [{sheetId, row: 0, col: 6, reason: "changed"}]});
      expect(value(loaded.runtime, 0, 6)).toEqual(zero);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("restores zero through undo and redo and pastes the formula result as literal zero", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}, {row: 0, col: 6, input: "=A1"}]});
    const before = runtime.snapshot();
    const cleared = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: ""}]});
    expect(cleared.status).toBe("committed");
    if (cleared.status !== "committed") throw Error("Expected clear commit");
    const after = runtime.snapshot();
    expect(value(runtime, 0, 6)).toEqual(zero);
    expect((await runtime.restore(cleared.commit.history, "undo")).status).toBe("committed");
    expect(value(runtime, 0, 6)).toEqual({kind: "number", value: 5});
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(cleared.commit.history, "redo")).status).toBe("committed");
    expect(value(runtime, 0, 6)).toEqual(zero);
    expect(runtime.snapshot().document()).toEqual(after.document());
    const sources = [runtime.snapshot().captureRange(sheetId, {start: {row: 0, col: 6}, end: {row: 0, col: 6}})];
    expect((await runtime.execute({kind: "range.pasteSpecial", sources, targetSheetId: sheetId,
      targetRange: {start: {row: 0, col: 8}, end: {row: 0, col: 8}},
      options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.value).toEqual(zero);
    expect(runtime.snapshot().cellEditorInput(sheetId, {row: 0, col: 8})).toBe("0");
    const saved = runtime.snapshot().document().sheets[sheetId].cells;
    expect(saved).toHaveLength(2);
    expect(saved.find(cell => cell.col === 8)?.data.content).toMatchObject({kind: "literal", input: "0", value: zero});
    expect(before.cell(sheetId, {row: 0, col: 6})?.value).toEqual({kind: "number", value: 5});
  } finally {runtime.dispose();}
});

it("keeps malformed scalar undefined with or without hyperlinks as VALUE but fills array holes with backend zero", async () => {
  const blank = () => null;
  const missing = () => undefined as unknown as FormulaResult;
  const pack: FormulaFunctionPack = {functions: [
    {id: "missing", canonicalName: "MISSING", category: "test", impl: missing},
    {id: "holes", canonicalName: "HOLES", category: "test", impl: () => ({kind: "array", height: 3, width: 2,
      values: [[null, undefined], undefined, []]} as unknown as FormulaResult)},
    {id: "blanklink", canonicalName: "BLANKLINK", category: "test", impl: blank,
      resultCall: {implementation: blank, execute: () => ({kind: "evaluation", value: null, hyperlinkTargets: [["http://x"]]})}},
    {id: "missinglink", canonicalName: "MISSINGLINK", category: "test", impl: missing,
      resultCall: {implementation: missing, execute: () => ({kind: "evaluation", value: missing(), hyperlinkTargets: [["http://x"]]})}},
  ]};
  const customOptions = {formulaFunctionPacks: [pack], numericBackend: {...numberBackend,
    fromNumber: (n: number) => numberBackend.fromNumber(n === 0 ? 17 : n)}};
  const runtime = createWorkbookRuntime(customOptions, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 6, input: "=MISSING()"}, {row: 2, col: 6, input: "=HOLES()"},
      {row: 0, col: 8, input: "=A1"}, {row: 1, col: 8, input: "=BLANKLINK()"},
      {row: 2, col: 8, input: "=MISSINGLINK()"},
    ]})).status).toBe("committed");
    const check = (target: WorkbookRuntime) => {
      expect(value(target, 0, 6)).toEqual({kind: "error", type: "#VALUE!"});
      expect([value(target, 2, 6), value(target, 2, 7), value(target, 3, 6), value(target, 3, 7), value(target, 4, 6), value(target, 4, 7)]).toEqual([
        {kind: "number", value: 17}, {kind: "number", value: 17}, {kind: "number", value: 17},
        {kind: "number", value: 17}, {kind: "number", value: 17}, {kind: "number", value: 17},
      ]);
      expect(value(target, 0, 8)).toEqual({kind: "number", value: 17});
      expect(target.snapshot().cell(sheetId, {row: 1, col: 8})).toMatchObject({value: {kind: "number", value: 17}, formulaHyperlinkTarget: "http://x"});
      expect(value(target, 2, 8)).toEqual({kind: "error", type: "#VALUE!"});
      expect(target.snapshot().cell(sheetId, {row: 2, col: 8})?.formulaHyperlinkTarget).toBeUndefined();
    };
    check(runtime);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), customOptions, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {check(loaded.runtime); expect(loaded.report.changedCells).toBe(0);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("keeps Name Manager and named arguments blank while the named cell result becomes zero", async () => {
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "BlankName", sheetId,
      baseCell: {row: 0, col: 0}, refersTo: "=$A$1"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 6, input: "=BlankName"},
      {row: 1, col: 6, input: '=CONCATENATE("<",BlankName,">")'},
    ]})).status).toBe("committed");
    const snapshot = runtime.snapshot();
    expect(snapshot.definedNameValue(getNamedRangeStorageKey("BlankName"), sheetId, {row: 0, col: 0})).toEqual({kind: "scalar", value: null});
    expect(value(runtime, 0, 6)).toEqual(zero);
    expect(value(runtime, 1, 6)).toBe("<>");
  } finally {runtime.dispose();}
});
