import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {CALCULATION_SEMANTICS_VERSION, createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument, type WorkbookRuntime} from "../index";

type Mutable<T> = {-readonly [K in keyof T]: Mutable<T[K]>};
const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const number = (value: number) => ({kind: "number" as const, value});
const clone = <T>(value: T): Mutable<T> => JSON.parse(JSON.stringify(value));
const value = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().cell("sheet-1", {row, col})?.value;
const previousReport = {changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
  resourceErrors: 0, samples: [], semanticsChanged: true, savedSemantics: 1};
function open(document: WorkbookDocument) {
  const loaded = loadWorkbookRuntime(document, {...packs, resultAgreement: "recompute"}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  return loaded;
}
async function build(writes: {row: number; col: number; input: string}[]) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12, ...packs}, error => {throw error;});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
  return runtime;
}
beforeEach(() => {
  vi.stubEnv("TZ", "UTC");
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2025-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.25);
});
afterEach(() => {vi.restoreAllMocks(); vi.useRealTimers(); vi.unstubAllEnvs();});

it("E1-E3 recomputes E1 cached as 126 to 125 at a future stamp and strictly rejects the disagreement", async () => {
  const source = await build([{row: 0, col: 4, input: "=100+25"}]);
  try {
    const document = clone(source.snapshot().document());
    document.results.evaluation.calculationSemantics = CALCULATION_SEMANTICS_VERSION + 1;
    expect(document.results.cells["sheet-1"]).toHaveLength(1);
    document.results.cells["sheet-1"][0].data.value = number(126);
    const loaded = open(document);
    try {
      expect(value(loaded.runtime, 0, 4)).toEqual(number(125));
      expect(loaded.runtime.snapshot().document().results.cells["sheet-1"]).toEqual([
        {row: 0, col: 4, data: {value: number(125)}},
      ]);
      expect(loaded.report).toEqual({...previousReport, savedSemantics: CALCULATION_SEMANTICS_VERSION + 1, changedCells: 1,
        samples: [{sheetId: "sheet-1", row: 0, col: 4, reason: "changed"}]});
      expect(loadWorkbookRuntime(document, packs, error => {throw error;})).toMatchObject({status: "rejected",
        message: "Saved results disagree with recalculation: 1 cell result(s)."});
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("E6 retains a perturbed manual Pivot capture at stamp 1 and derives its total from that capture", async () => {
  const source = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 0, col: 4, input: '=GETPIVOTDATA("Sum",$I$1)'}]);
  try {
    expect((await source.execute({kind: "pivot.create", name: "Manual", sheetId: "sheet-1", anchor: {row: 0, col: 8},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const document = clone(source.snapshot().document());
    document.results.evaluation.calculationSemantics = 1;
    expect(Object.keys(document.results.pivots)).toEqual(["pivot-1"]);
    const capture = document.results.pivots["pivot-1"].sourceSnapshot;
    expect(capture.records).toEqual([{amount: number(3)}, {amount: number(9)}]);
    capture.records[1].amount = number(40);
    const loaded = open(document);
    try {
      const opened = loaded.runtime.snapshot().document();
      expect(Object.keys(opened.results.pivots)).toEqual(["pivot-1"]);
      expect(opened.results.pivots["pivot-1"].sourceSnapshot).toEqual(capture);
      expect(opened.results.pivots["pivot-1"].result.cells).toHaveLength(1);
      expect(opened.results.pivots["pivot-1"].result.cells[0].value).toEqual(number(43)); // 3 + 40, not live 3 + 9.
      expect(value(loaded.runtime, 2, 0)).toEqual(number(9));
      expect(value(loaded.runtime, 1, 9)).toEqual(number(43));
      expect(value(loaded.runtime, 0, 4)).toEqual(number(43));
      expect(loaded.report).toEqual({...previousReport, changedCells: 1, changedPivots: 1,
        samples: [{sheetId: "sheet-1", row: 0, col: 4, reason: "changed"}]});
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("E7 replays perturbed per-formula seed and times at stamp 1 through filter settling", async () => {
  const source = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 0, col: 2, input: "=RAND()*SUBTOTAL(109,A2:A3)"},
    {row: 1, col: 2, input: "=NOW()+SUBTOTAL(109,A2:A3)"},
    {row: 2, col: 2, input: "=TODAY()+SUBTOTAL(109,A2:A3)"}]);
  try {
    expect((await source.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    const document = clone(source.snapshot().document());
    document.results.evaluation.calculationSemantics = 1;
    expect(document.results.formulaEvaluations["sheet-1"]).toHaveLength(3);
    const evaluations = [
      {row: 0, col: 2, data: {timeZoneOffsetMinutes: 0, randomSeed: 42, time: 1704196800000}},
      {row: 1, col: 2, data: {timeZoneOffsetMinutes: 0, randomSeed: 43, time: 1704196800000}},
      {row: 2, col: 2, data: {timeZoneOffsetMinutes: 0, randomSeed: 44, time: 1704304800000}},
    ];
    document.results.formulaEvaluations["sheet-1"] = evaluations;
    // Force a second calculation pass; replaySeeds:false would replace all three inputs with the workbook stamp.
    expect(document.results.filteredRows["sheet-1"]).toEqual({1: true});
    document.results.filteredRows["sheet-1"] = {};
    const loaded = open(document);
    try {
      const opened = loaded.runtime.snapshot().document();
      expect(opened.results.formulaEvaluations["sheet-1"]).toEqual(evaluations);
      expect(opened.results.cells["sheet-1"]).toHaveLength(6);
      expect(opened.results.filteredRows["sheet-1"]).toEqual({1: true});
      // RAND's stream was calculated independently with unsigned integer arithmetic in Python:
      // seed 42, owner ["cell","sheet-1",0,2] yields 13299134 / 2^32, then multiply by visible 9.
      expect(value(loaded.runtime, 0, 2)).toEqual(number(0.027868013363331556));
      // 2024-01-02 noon is serial 45293.5; 2024-01-03 18:00 truncates to 45294. Both add visible 9.
      expect(value(loaded.runtime, 1, 2)).toEqual(number(45302.5));
      expect(value(loaded.runtime, 2, 2)).toEqual(number(45303));
      expect(loaded.report).toEqual({...previousReport, changedCells: 3, changedFilterRows: 1, samples: [
        {sheetId: "sheet-1", row: 0, col: 2, reason: "changed"},
        {sheetId: "sheet-1", row: 1, col: 2, reason: "changed"},
        {sheetId: "sheet-1", row: 2, col: 2, reason: "changed"},
      ]});
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("E8 keeps D7's saved claim on E7 at stamp 1 although a fresh newcomer pair awards E7 to E6", async () => {
  const source = await build([{row: 6, col: 3, input: "={1,2}"}]);
  const fresh = await build([{row: 5, col: 4, input: "={10;20}"}, {row: 6, col: 3, input: "={1,2}"}]);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 4, input: "={10;20}"}]})).status).toBe("committed");
    const document = clone(source.snapshot().document());
    document.results.evaluation.calculationSemantics = 1;
    const loaded = open(document);
    try {
      // Owner Q2: the spill the user saw keeps its cells. Load can differ from a fresh build by design.
      expect(value(fresh, 5, 4)).toEqual(number(10));
      expect(value(fresh, 6, 3)).toEqual({kind: "error", type: "#SPILL!"});
      expect(value(fresh, 6, 4)).toEqual(number(20));
      expect(loaded.runtime.snapshot().document().results.cells["sheet-1"]).toEqual([
        {row: 5, col: 4, data: {value: {kind: "error", type: "#SPILL!"}}},
        {row: 6, col: 3, data: {value: number(1), spill: {kind: "anchor", height: 1, width: 2}}},
        {row: 6, col: 4, data: {value: number(2), spill: {kind: "child", anchor: {row: 6, col: 3}}}},
      ]);
      expect(loaded.report).toEqual(previousReport);
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose(); fresh.dispose();}
});
