import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime, type WorkbookLoadReport, type WorkbookRuntime, CALCULATION_SEMANTICS_VERSION} from "../index";

// Loading one pipeline, two modes: recompute opens what recalculation produces
// and reports the differences from the saved results; strict refuses unless the
// report is all zero. Every fixture below is a saved file made stale by editing
// the exported JSON, so the saved results are what an older engine, a hand edit
// or a half-written file would leave behind.

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const NOTHING: WorkbookLoadReport = {changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0, resourceErrors: 0,
  samples: [], semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION};
type Doc = any;

const json = <T>(value: T): T => JSON.parse(JSON.stringify(value));
async function build(writes: {row: number; col: number; input: string}[], rows = 20, cols = 12) {
  const runtime = createWorkbookRuntime({rows, cols, ...packs}, error => {throw error;});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
  return runtime;
}
const exported = (runtime: WorkbookRuntime): Doc => json(runtime.snapshot().document());
const authoredAt = (doc: Doc, row: number, col: number) => doc.sheets["sheet-1"].cells.find((cell: Doc) => cell.row === row && cell.col === col);
const savedAt = (doc: Doc, row: number, col: number) => doc.results.cells["sheet-1"].find((cell: Doc) => cell.row === row && cell.col === col);
const setFormula = (doc: Doc, row: number, col: number, formula: string) => { authoredAt(doc, row, col).data.content.formula = formula; };
const num = (value: number) => ({kind: "number", value});

function recompute(doc: Doc, options: object = {}) {
  const outcome = loadWorkbookRuntime(json(doc), {...packs, resultAgreement: "recompute", ...options}, error => {throw error;});
  if (outcome.status !== "loaded") throw new Error(`Recompute rejected: ${JSON.stringify(outcome)}`);
  return outcome;
}
const strict = (doc: Doc) => loadWorkbookRuntime(json(doc), packs, error => {throw error;});
const value = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().cell("sheet-1", {row, col})?.value;

/** What was opened, once saved again, reloads strictly with nothing to report. */
function expectStrictRoundTrip(loaded: {runtime: WorkbookRuntime}) {
  const again = strict(loaded.runtime.snapshot().document());
  if (again.status !== "loaded") throw new Error(`Strict reload rejected: ${JSON.stringify(again)}`);
  expect(again.report).toEqual(NOTHING);
  expect(json(again.runtime.snapshot().document())).toEqual(json(loaded.runtime.snapshot().document()));
}
function expectStrictRefuses(doc: Doc) {
  expect(strict(doc)).toMatchObject({status: "rejected", code: "invalidDocument", message: expect.stringContaining("Saved results disagree with recalculation")});
}

describe("a saved file that agrees with recalculation", () => {
  it("loads identically in both modes with an all-zero report, including volatile functions", async () => {
    const runtime = await build([{row: 0, col: 0, input: "=RAND()"}, {row: 1, col: 0, input: "=NOW()"}, {row: 2, col: 0, input: "=RANDARRAY(2,2)"},
      {row: 5, col: 0, input: "3"}, {row: 6, col: 0, input: "9"}]);
    const doc = exported(runtime);
    const first = recompute(doc), second = strict(doc);
    if (second.status !== "loaded") throw new Error(JSON.stringify(second));
    expect(first.report).toEqual(NOTHING);
    expect(second.report).toEqual(NOTHING);
    expect(json(first.runtime.snapshot().document())).toEqual(doc);
    expect(json(second.runtime.snapshot().document())).toEqual(doc);
  });

  it("keeps a RAND that depends on SUBTOTAL inside a filtered range exactly as saved, in both modes", async () => {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"}, {row: 3, col: 0, input: "7"},
      {row: 0, col: 2, input: "=RAND()*SUBTOTAL(109,A2:A4)"}, {row: 1, col: 2, input: "=RANDARRAY(1,2)+SUBTOTAL(103,A2:A4)"}]);
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    // An unrelated later edit leaves the volatile cells with the stamp of their last evaluation.
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 8, col: 8, input: "x"}]})).status).toBe("committed");
    const doc = exported(runtime);
    expect(doc.results.filteredRows["sheet-1"]).toEqual({1: true});
    const first = recompute(doc), second = strict(doc);
    if (second.status !== "loaded") throw new Error(JSON.stringify(second));
    expect(first.report).toEqual(NOTHING);
    expect(second.report).toEqual(NOTHING);
    expect(json(first.runtime.snapshot().document())).toEqual(doc);
  });
});

describe("settling on load replays each formula's saved seed and time", () => {
  const evaluationOf = (doc: Doc, row: number, col: number) => doc.results.formulaEvaluations["sheet-1"].find((cell: Doc) => cell.row === row && cell.col === col).data;

  it("keeps a RAND that depends on SUBTOTAL when filter settling re-evaluates it after a view-only command", async () => {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
      {row: 0, col: 2, input: "=RAND()*SUBTOTAL(109,A2:A3)"}]);
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).status).toBe("committed");
    const doc = exported(runtime), saved = evaluationOf(doc, 0, 2), savedValue = savedAt(doc, 0, 2).data.value.value;
    expect(saved.randomSeed).not.toBe(doc.results.evaluation.randomSeed); // the command stamp moved on; the formula keeps its own
    doc.results.filteredRows["sheet-1"] = {}; // forces the filter loop to settle again
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedFilterRows: 1});
    const opened = json(loaded.runtime.snapshot().document());
    expect(evaluationOf(opened, 0, 2)).toEqual(saved);
    expect(value(loaded.runtime, 0, 2)).toEqual(num(savedValue));
  });

  it("keeps a RAND that depends on a PivotTable total when pivot settling recalculates it", async () => {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
      {row: 0, col: 4, input: '=RAND()*GETPIVOTDATA("Sum",$I$1)'}]);
    expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 8},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).status).toBe("committed");
    const doc = exported(runtime), saved = evaluationOf(doc, 0, 4), savedValue = savedAt(doc, 0, 4).data.value.value;
    expect(saved.time).toBeLessThan(doc.results.evaluation.time);
    // The source cell and its cache now say 10, but the saved report still adds up 3 + 9.
    authoredAt(doc, 2, 0).data.content = {kind: "literal", input: "10", value: num(10), source: {kind: "number", fractionDigits: 0, isPercent: false}};
    savedAt(doc, 2, 0).data.value = num(10);
    const loaded = recompute(doc);
    expect(loaded.report).toMatchObject({changedPivots: 1, changedCells: 1});
    expect(evaluationOf(json(loaded.runtime.snapshot().document()), 0, 4)).toEqual(saved);
    expect((value(loaded.runtime, 0, 4) as {value: number}).value).toBeCloseTo(savedValue / 12 * 13, 10);
  });
});

describe("recomputing a stale file", () => {
  async function filtered() {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}, {row: 2, col: 0, input: "=2+4"}, {row: 3, col: 0, input: "1"},
      {row: 0, col: 2, input: "=SUBTOTAL(109,A2:A4)"}]);
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    return exported(runtime);
  }

  it("(a) derives fresh hidden rows and visibility-aware formulas when a criterion's formula result was stale", async () => {
    const doc = await filtered();
    expect(doc.results.filteredRows["sheet-1"]).toEqual({3: true});
    expect(savedAt(doc, 0, 2).data.value).toEqual(num(16));
    setFormula(doc, 2, 0, "=2+2"); // the saved 6 is stale: the formula now gives 4, which the filter hides
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 2, changedFilterRows: 1, samples: [
      {sheetId: "sheet-1", row: 0, col: 2, reason: "changed"}, {sheetId: "sheet-1", row: 2, col: 0, reason: "changed"}]});
    expect(Object.isFrozen(loaded.report)).toBe(true);
    expect(Object.isFrozen(loaded.report.samples)).toBe(true);
    expect(loaded.runtime.snapshot().document().results.filteredRows["sheet-1"]).toEqual({2: true, 3: true});
    expect(value(loaded.runtime, 2, 0)).toEqual(num(4));
    expect(value(loaded.runtime, 0, 2)).toEqual(num(10));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("(a) recomputes a stale saved formula result in place", async () => {
    const doc = await filtered();
    savedAt(doc, 2, 0).data.value = num(4); // the saved result is wrong; the saved hidden rows follow it
    doc.results.filteredRows["sheet-1"] = {2: true, 3: true};
    savedAt(doc, 0, 2).data.value = num(10);
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 2, changedFilterRows: 1, samples: [
      {sheetId: "sheet-1", row: 0, col: 2, reason: "changed"}, {sheetId: "sheet-1", row: 2, col: 0, reason: "changed"}]});
    expect(loaded.runtime.snapshot().document().results.filteredRows["sheet-1"]).toEqual({3: true});
    expect(value(loaded.runtime, 0, 2)).toEqual(num(16));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  async function pivoted(refreshPolicy: "manual" | "onSourceChange", third = "=4+5") {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: third},
      {row: 0, col: 4, input: '=GETPIVOTDATA("Sum",$I$1)'}]);
    expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 8},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    return exported(runtime);
  }

  it("(b) refreshes an automatic PivotTable and its GETPIVOTDATA dependents in the same load", async () => {
    const doc = await pivoted("onSourceChange");
    expect(savedAt(doc, 0, 4).data.value).toEqual(num(12));
    setFormula(doc, 2, 0, "=4+6");
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 2, changedPivots: 1, samples: [
      {sheetId: "sheet-1", row: 0, col: 4, reason: "changed"}, {sheetId: "sheet-1", row: 2, col: 0, reason: "changed"}]});
    expect(value(loaded.runtime, 2, 0)).toEqual(num(10));
    expect(value(loaded.runtime, 1, 9)).toEqual(num(13)); // the report's grand total
    expect(value(loaded.runtime, 0, 4)).toEqual(num(13));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  /** The source cell now holds 10 and its saved cache says so, but the saved report was never refreshed from 9. */
  function sourceEditedUnderneathReport(doc: Doc) {
    authoredAt(doc, 2, 0).data.content = {kind: "literal", input: "10", value: num(10), source: {kind: "number", fractionDigits: 0, isPercent: false}};
    savedAt(doc, 2, 0).data.value = num(10);
  }

  it("(b) refreshes an automatic PivotTable whose saved result disagrees with its saved source cells", async () => {
    const doc = await pivoted("onSourceChange", "9");
    sourceEditedUnderneathReport(doc);
    savedAt(doc, 0, 4).data.value = num(13);
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedPivots: 1});
    expect(value(loaded.runtime, 1, 9)).toEqual(num(13));
    expect(value(loaded.runtime, 0, 4)).toEqual(num(13));
    expect(loaded.runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot.records[1].amount).toEqual(num(10));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("(b) recomputes an automatic PivotTable whose saved layout value was altered, as a counted difference", async () => {
    const doc = await pivoted("onSourceChange");
    const total = doc.results.pivots["pivot-1"].layout.cells.find((cell: Doc) => cell.value?.kind === "number");
    expect(total.value).toEqual(num(12));
    total.value = num(99);
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedPivots: 1});
    expect(value(loaded.runtime, 1, 9)).toEqual(num(12));
    const reopened: Doc = json(loaded.runtime.snapshot().document());
    expect(reopened.results.pivots["pivot-1"].layout.cells.find((cell: Doc) => cell.value?.kind === "number").value).toEqual(num(12));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("discards a saved spill child sitting where a PivotTable is generated, and keeps the report", async () => {
    const doc = await pivoted("onSourceChange");
    doc.results.cells["sheet-1"].push({row: 1, col: 9, data: {value: num(5), spill: {kind: "child", anchor: {row: 0, col: 3}}}});
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 1, samples: [{sheetId: "sheet-1", row: 1, col: 9, reason: "changed"}]});
    expect(value(loaded.runtime, 1, 9)).toEqual(num(12));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("(e) marks an equal-revision manual PivotTable stale when its source formula was altered", async () => {
    const doc = await pivoted("manual");
    expect(doc.pivotSources["pivot-source-1"].revision).toBe(1);
    setFormula(doc, 2, 0, "=4+6");
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 1, changedPivots: 1,
      samples: [{sheetId: "sheet-1", row: 2, col: 0, reason: "changed"}]});
    const opened = loaded.runtime.snapshot().document();
    expect(opened.pivotSources["pivot-source-1"].revision).toBe(2);
    expect(opened.results.pivots["pivot-1"].sourceRevision).toBe(1);
    expect(value(loaded.runtime, 1, 9)).toEqual(num(12)); // a manual report keeps what it captured
    expect(value(loaded.runtime, 0, 4)).toEqual(num(12));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("(e) marks an equal-revision manual PivotTable stale when only its saved snapshot disagrees with the source", async () => {
    const doc = await pivoted("manual", "9");
    sourceEditedUnderneathReport(doc);
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedPivots: 1});
    const opened = loaded.runtime.snapshot().document();
    expect(opened.pivotSources["pivot-source-1"].revision).toBe(2);
    expect(opened.results.pivots["pivot-1"].sourceRevision).toBe(1);
    expect(value(loaded.runtime, 1, 9)).toEqual(num(12));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("(e) leaves a manual PivotTable with an older revision than its source alone", async () => {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"}]);
    expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 8},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "19"}]})).status).toBe("committed");
    const doc = exported(runtime);
    expect(doc.pivotSources["pivot-source-1"].revision).toBe(2);
    const loaded = recompute(doc), again = strict(doc);
    if (again.status !== "loaded") throw new Error(JSON.stringify(again));
    expect(loaded.report).toEqual(NOTHING);
    expect(again.report).toEqual(NOTHING);
    expect(value(loaded.runtime, 1, 9)).toEqual(num(12));
  });

  it("(c) frees a spill that the saved, larger PivotTable region blocked", async () => {
    const runtime = await build([{row: 0, col: 0, input: "Cat"}, {row: 0, col: 1, input: "Amt"},
      {row: 1, col: 0, input: "a"}, {row: 1, col: 1, input: "1"}, {row: 2, col: 0, input: "b"}, {row: 2, col: 1, input: "2"},
      {row: 3, col: 0, input: "c"}, {row: 3, col: 1, input: "3"}]);
    expect((await runtime.execute({kind: "pivot.create", name: "ByCat", sheetId: "sheet-1", anchor: {row: 0, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["cat", "amt"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: ["cat"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amt", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    // Row 4 holds the report's last row (the grand total) in columns F:G, so a spill that reaches it from the left is blocked.
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 3, input: "=SEQUENCE(1,3)"}]})).status).toBe("committed");
    const doc = exported(runtime);
    expect(savedAt(doc, 4, 3).data).toEqual({value: {kind: "error", type: "#SPILL!"}});
    expect(doc.results.pivots["pivot-1"].layout.height).toBe(5);
    // The source lost its "c": the report shrinks to four rows and no longer reaches row 5.
    authoredAt(doc, 3, 0).data.content = {kind: "literal", input: "b", value: "b", source: {kind: "text"}};
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 4, changedPivots: 1, samples: [
      {sheetId: "sheet-1", row: 3, col: 0, reason: "changed"}, {sheetId: "sheet-1", row: 4, col: 3, reason: "changed"},
      {sheetId: "sheet-1", row: 4, col: 4, reason: "changed"}, {sheetId: "sheet-1", row: 4, col: 5, reason: "changed"}]});
    expect([value(loaded.runtime, 4, 3), value(loaded.runtime, 4, 4), value(loaded.runtime, 4, 5)]).toEqual([num(1), num(2), num(3)]);
    expect(loaded.runtime.snapshot().document().results.pivots["pivot-1"].layout.height).toBe(4);
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("(d) grows a spill that recomputes taller than the saved one", async () => {
    const runtime = await build([{row: 0, col: 3, input: "=SEQUENCE(3,1)"}]);
    const doc = exported(runtime);
    setFormula(doc, 0, 3, "=SEQUENCE(5,1)");
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 3, samples: [
      {sheetId: "sheet-1", row: 0, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 3, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 4, col: 3, reason: "changed"}]});
    expect([0, 1, 2, 3, 4].map(row => value(loaded.runtime, row, 3))).toEqual([num(1), num(2), num(3), num(4), num(5)]);
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("removes a saved spill that no longer fits and reports its cells", async () => {
    const runtime = await build([{row: 0, col: 3, input: "=SEQUENCE(3,1)"}]);
    const doc = exported(runtime);
    setFormula(doc, 0, 3, "=1");
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 3, samples: [
      {sheetId: "sheet-1", row: 0, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 1, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 2, col: 3, reason: "changed"}]});
    expect([value(loaded.runtime, 0, 3), value(loaded.runtime, 1, 3)]).toEqual([num(1), undefined]);
    expectStrictRoundTrip(loaded);
  });
});

describe("saved spill claims are retained inputs, hardened on load", () => {
  // X (A.. column 1) spills down and Y (row 1) spills right; both want (1,1). Saved claims overlap there.
  async function colliding() {
    const runtime = await build([{row: 0, col: 1, input: "=SEQUENCE(3,1)"}, {row: 1, col: 0, input: "=SEQUENCE(1,3)"}]);
    return exported(runtime);
  }

  it("keeps the spill that held the cells when the claims are honest", async () => {
    const doc = await colliding();
    const loaded = recompute(doc), again = strict(doc);
    if (again.status !== "loaded") throw new Error(JSON.stringify(again));
    expect(loaded.report).toEqual(NOTHING);
    expect(again.report).toEqual(NOTHING);
    expect(json(loaded.runtime.snapshot().document())).toEqual(doc);
  });

  it("drops overlapping saved claims, ranks the rivals by anchor and counts the dropped cells; strict refuses", async () => {
    const doc = await colliding();
    // Hand-made file: Y also claims (1,1), which X shows. Saved cells: X shows its three, Y claims a 1x3 and shows (1,2).
    doc.results.cells["sheet-1"] = [
      {row: 0, col: 1, data: {value: num(1), spill: {kind: "anchor", height: 3, width: 1}}},
      {row: 1, col: 0, data: {value: num(1), spill: {kind: "anchor", height: 1, width: 3}}},
      {row: 1, col: 1, data: {value: num(2), spill: {kind: "child", anchor: {row: 0, col: 1}}}},
      {row: 1, col: 2, data: {value: num(3), spill: {kind: "child", anchor: {row: 1, col: 0}}}},
      {row: 2, col: 1, data: {value: num(3), spill: {kind: "child", anchor: {row: 0, col: 1}}}},
    ];
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, droppedClaimCells: 6, changedCells: 2, samples: [
      {sheetId: "sheet-1", row: 1, col: 0, reason: "changed"}, {sheetId: "sheet-1", row: 1, col: 2, reason: "changed"}]});
    // The upper-left anchor wins: X keeps its cells and Y shows #SPILL!.
    expect([0, 1, 2].map(row => value(loaded.runtime, row, 1))).toEqual([num(1), num(2), num(3)]);
    expect(value(loaded.runtime, 1, 0)).toEqual({kind: "error", type: "#SPILL!"});
    expect(value(loaded.runtime, 1, 2)).toBeUndefined();
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("ranks a rival of a saved claim that leaves the worksheet by anchor too: both are dropped", async () => {
    const runtime = await build([{row: 0, col: 1, input: "=SEQUENCE(3,1)"}, {row: 1, col: 0, input: "=SEQUENCE(1,3)"}], 6, 6);
    const doc = exported(runtime);
    doc.results.cells["sheet-1"] = [
      {row: 0, col: 1, data: {value: num(1), spill: {kind: "anchor", height: 40, width: 1}}},
      {row: 1, col: 0, data: {value: num(1), spill: {kind: "anchor", height: 1, width: 3}}},
      {row: 1, col: 1, data: {value: num(2), spill: {kind: "child", anchor: {row: 0, col: 1}}}},
      {row: 1, col: 2, data: {value: num(3), spill: {kind: "child", anchor: {row: 1, col: 0}}}},
      {row: 2, col: 1, data: {value: num(3), spill: {kind: "child", anchor: {row: 0, col: 1}}}},
    ];
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, droppedClaimCells: 43, changedCells: 3, samples: [
      {sheetId: "sheet-1", row: 0, col: 1, reason: "changed"}, {sheetId: "sheet-1", row: 1, col: 0, reason: "changed"}, {sheetId: "sheet-1", row: 1, col: 2, reason: "changed"}]});
    expect([0, 1, 2].map(row => value(loaded.runtime, row, 1))).toEqual([num(1), num(2), num(3)]);
    expect(value(loaded.runtime, 1, 0)).toEqual({kind: "error", type: "#SPILL!"});
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("decides overlap between claim rectangles without walking their cells", async () => {
    // Ten formulas each claim the whole 1000 x 1000 area, so every claim overlaps every other.
    const runtime = await build(Array.from({length: 10}, (_, col) => ({row: 0, col, input: "=1"})), 1000, 1010);
    const doc = exported(runtime);
    for (let col = 0; col < 10; col++) savedAt(doc, 0, col).data.spill = {kind: "anchor", height: 1000, width: 1000};
    let pauses = 0;
    const loaded = await startLoadWorkbookRuntime(json(doc), {...packs, resultAgreement: "recompute", preparationScheduler: async () => { pauses++; }}, error => {throw error;}).result;
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    expect(loaded.report).toMatchObject({droppedClaimCells: 10_000_000, changedCells: 10});
    // Walking the cells took thousands of host pauses (one per 1,024 cells); the rectangle sweep needs a handful.
    expect(pauses).toBeLessThan(100);
  });

  it("ignores a saved claim that leaves the worksheet, and a claim over a cell that is not an authored formula", async () => {
    const runtime = await build([{row: 0, col: 3, input: "=SEQUENCE(2,1)"}, {row: 5, col: 5, input: "7"}], 6, 6);
    const doc = exported(runtime);
    savedAt(doc, 0, 3).data.spill = {kind: "anchor", height: 40, width: 1}; // far beyond the six rows
    doc.results.cells["sheet-1"] = doc.results.cells["sheet-1"].filter((cell: Doc) => !(cell.row === 1 && cell.col === 3));
    savedAt(doc, 5, 5).data = {value: num(7), spill: {kind: "anchor", height: 1, width: 1}}; // a literal cannot claim
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, droppedClaimCells: 40, changedCells: 3, samples: [
      {sheetId: "sheet-1", row: 0, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 1, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 5, col: 5, reason: "changed"}]});
    expect([value(loaded.runtime, 0, 3), value(loaded.runtime, 1, 3)]).toEqual([num(1), num(2)]);
    expectStrictRefuses(doc);
  });
});

describe("saved results that contradict the authored cells are differences, not undecodable files", () => {
  it.each([
    {name: "an orphan scalar result", change: (doc: Doc) => { doc.results.cells["sheet-1"].push({row: 9, col: 9, data: {value: null}}); }, cells: 1},
    {name: "a missing formula result", change: (doc: Doc) => { doc.results.cells["sheet-1"] = doc.results.cells["sheet-1"].filter((cell: Doc) => !(cell.row === 0 && cell.col === 2)); }, cells: 1},
    {name: "a literal cache that disagrees with the authored value", change: (doc: Doc) => { savedAt(doc, 1, 0).data.value = num(99); }, cells: 1},
    {name: "a formula result that is a spill child", change: (doc: Doc) => { savedAt(doc, 0, 2).data = {value: num(1), spill: {kind: "child", anchor: {row: 4, col: 4}}}; }, cells: 1},
    {name: "a spill anchor on a literal", change: (doc: Doc) => { savedAt(doc, 1, 0).data = {value: num(3), spill: {kind: "anchor", height: 1, width: 2}}; }, cells: 1},
    {name: "a result for a cell that is blank", change: (doc: Doc) => { doc.results.cells["sheet-1"].push({row: 7, col: 0, data: {value: num(1)}}); }, cells: 1},
  ])("$name", async ({change, cells}) => {
    const runtime = await build([{row: 1, col: 0, input: "3"}, {row: 0, col: 2, input: "=A2*2"}]);
    const doc = exported(runtime);
    change(doc);
    const loaded = recompute(doc);
    expect(loaded.report.changedCells).toBe(cells);
    expect(loaded.report.samples).toHaveLength(1);
    expect(value(loaded.runtime, 0, 2)).toEqual(num(6));
    expect(value(loaded.runtime, 1, 0)).toEqual(num(3));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("a saved spill over a merged range is a difference, and the merge wins", async () => {
    const runtime = await build([{row: 0, col: 0, input: "=SEQUENCE(1,3)"}]);
    const doc = exported(runtime);
    doc.sheets["sheet-1"].merges = {"0,1": {start: {row: 0, col: 1}, end: {row: 1, col: 2}}};
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 3, samples: [
      {sheetId: "sheet-1", row: 0, col: 0, reason: "changed"}, {sheetId: "sheet-1", row: 0, col: 1, reason: "changed"}, {sheetId: "sheet-1", row: 0, col: 2, reason: "changed"}]});
    expect(value(loaded.runtime, 0, 0)).toEqual({kind: "error", type: "#SPILL!"});
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("reports an absent literal cache, because saving would write it back", async () => {
    const runtime = await build([{row: 1, col: 0, input: "3"}, {row: 0, col: 2, input: "=A2*2"}]);
    const doc = exported(runtime);
    doc.results.cells["sheet-1"] = doc.results.cells["sheet-1"].filter((cell: Doc) => !(cell.row === 1 && cell.col === 0));
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 1, samples: [{sheetId: "sheet-1", row: 1, col: 0, reason: "changed"}]});
    expect(json(loaded.runtime.snapshot().document())).toEqual(exported(runtime));
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });

  it("orders samples by the sheet order of the workbook, not by the order the sheets were created", async () => {
    const runtime = await build(Array.from({length: 6}, (_, row) => ({row, col: 0, input: `=${row}+1`})));
    expect((await runtime.execute({kind: "sheet.create", name: "Second"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: Array.from({length: 6}, (_, row) => ({row, col: 0, input: `=${row}+2`}))})).status).toBe("committed");
    const doc = exported(runtime);
    expect(doc.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    doc.sheetOrder = ["sheet-2", "sheet-1"];
    for (const id of ["sheet-1", "sheet-2"]) for (const cell of doc.results.cells[id]) cell.data.value = num(-1);
    const loaded = recompute(doc);
    expect(loaded.report.changedCells).toBe(12);
    expect(loaded.report.samples.map(sample => `${sample.sheetId}:${sample.row}:${sample.col}`)).toEqual([
      "sheet-2:0:0", "sheet-2:1:0", "sheet-2:2:0", "sheet-2:3:0", "sheet-2:4:0", "sheet-2:5:0",
      "sheet-1:0:0", "sheet-1:1:0", "sheet-1:2:0", "sheet-1:3:0"]);
  });

  it("limits and orders the samples: first ten differences, sheet order then row-major", async () => {
    const writes = Array.from({length: 12}, (_, index) => ({row: 11 - index, col: 0, input: `=${index}+1`}));
    const runtime = await build(writes, 20, 4);
    const doc = exported(runtime);
    for (const cell of doc.results.cells["sheet-1"]) cell.data.value = num(-1);
    const loaded = recompute(doc);
    expect(loaded.report.changedCells).toBe(12);
    expect(loaded.report.samples).toHaveLength(10);
    expect(loaded.report.samples.map(sample => sample.row)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8, 9]);
    expect(new Set(loaded.report.samples.map(sample => sample.reason))).toEqual(new Set(["changed"]));
  });
});

describe("color filters read the effective formatting of the recalculated workbook", () => {
  it("derives different hidden rows when the conditional format behind the filter is gone", async () => {
    const runtime = await build([{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "9"}]);
    const range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [range],
      condition: {type: "formula", formula: "=A1>5"}, format: {bgColor: "#0000ff"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range, hasHeaders: false,
      criteria: {0: {type: "color", target: "bgColor", color: "#0000ff"}}})).status).toBe("committed");
    const doc = exported(runtime);
    expect(doc.results.filteredRows["sheet-1"]).toEqual({0: true});
    doc.sheets["sheet-1"].conditionalFormats = [];
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedFilterRows: 1});
    expect(loaded.runtime.snapshot().document().results.filteredRows["sheet-1"]).toEqual({0: true, 1: true});
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
  });
});

describe("blocked spill regression: seed 687 of the differential harness", () => {
  it("strictly reloads live SPILL and recomputes the old cached CYCLE with exactly one disagreement", async () => {
    const runtime = createWorkbookRuntime({rows: 30, cols: 12, ...packs}, error => {throw error;});
    for (const name of ["Sheet2", "Sheet3"]) expect((await runtime.execute({kind: "sheet.create", name})).status).toBe("committed");
    for (const [row, col, input] of [[2, 1, "=TRANSPOSE(A3:C5)"], [9, 2, "=SORT(A4:E12)"]] as const) {
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row, col, input}]})).status).toBe("committed");
    }
    const spliced = await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "column", operation: "delete", index: 0, count: 2});
    if (spliced.status !== "committed") throw new Error(JSON.stringify(spliced));
    expect((await runtime.restore(spliced.commit.history, "undo")).status).toBe("committed");
    for (const [row, col, input] of [[1, 1, "=UNIQUE(D1:F11)"], [0, 2, '=FILTER(D4:E7,C6:D13>3,"none")']] as const) {
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row, col, input}]})).status).toBe("committed");
    }
    const doc = exported(runtime);
    expect(doc.results.cells["sheet-2"]).toHaveLength(56);
    expect(runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
    const current = recompute(doc);
    expect(current.report).toEqual(NOTHING);
    expectStrictRoundTrip(current);
    // Keep the loader's stale-cache coverage: stamp 2 could save the old plain CYCLE result.
    doc.results.evaluation.calculationSemantics = 2;
    const anchor = doc.results.cells["sheet-2"].filter((cell: Doc) => cell.row === 1 && cell.col === 1);
    expect(anchor).toHaveLength(1);
    anchor[0].data.value = {kind: "error", type: "#CYCLE!"};
    const loaded = recompute(doc);
    expect(loaded.report).toEqual({...NOTHING, changedCells: 1, semanticsChanged: true, savedSemantics: 2,
      samples: [{sheetId: "sheet-2", row: 1, col: 1, reason: "changed"}]});
    expect(loaded.runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
    expectStrictRefuses(doc);
    expectStrictRoundTrip(loaded);
    current.runtime.dispose(); loaded.runtime.dispose(); runtime.dispose();
  });
});

describe("what still refuses a document in both modes", () => {
  it("refuses structurally invalid results and a persisted agreement key", async () => {
    const runtime = await build([{row: 0, col: 0, input: "1"}]);
    for (const mutate of [
      (doc: Doc) => { doc.results.cells["sheet-1"].push({row: 0, col: 0, data: {value: null}}); },
      (doc: Doc) => { doc.results.cells["sheet-1"].push({row: 99, col: 0, data: {value: null}}); },
      (doc: Doc) => { doc.results.extra = {}; },
      (doc: Doc) => { delete doc.results.filteredRows; },
      (doc: Doc) => { doc.resultAgreement = "recompute"; },
      (doc: Doc) => { doc.results.resultAgreement = "recompute"; },
    ]) {
      const doc = exported(runtime); mutate(doc);
      for (const resultAgreement of ["strict", "recompute"] as const) {
        expect(loadWorkbookRuntime(json(doc), {...packs, resultAgreement}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      }
    }
  });

  it("rejects an unknown agreement option instead of guessing", async () => {
    const runtime = await build([{row: 0, col: 0, input: "1"}]);
    expect(() => loadWorkbookRuntime(exported(runtime), {...packs, resultAgreement: "lenient" as never}, () => {})).toThrow("strict or recompute");
  });

  it("refuses filters that never settle on open, with the specific code, in both modes", async () => {
    // Row 2's value depends on whether row 2 is visible, and the filter hides it exactly when it is 0.
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}, {row: 1, col: 1, input: "x"}]);
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    const doc = exported(runtime);
    authoredAt(doc, 1, 0).data.content = {kind: "formula", formula: "=IF(SUBTOTAL(103,B2:B2)=1,0,10)"};
    doc.results.formulaEvaluations["sheet-1"].push({row: 1, col: 0,
      data: {timeZoneOffsetMinutes: doc.results.evaluation.timeZoneOffsetMinutes, time: doc.results.evaluation.time, randomSeed: doc.results.evaluation.randomSeed}});
    for (const resultAgreement of ["strict", "recompute"] as const) {
      expect(loadWorkbookRuntime(json(doc), {...packs, resultAgreement}, () => {}))
        .toMatchObject({status: "rejected", code: "filterCalculationDidNotSettle"});
    }
  });

  it("refuses an automatic PivotTable that feeds its own source, in both modes", async () => {
    const runtime = await build([{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "0"}]);
    expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const doc = exported(runtime);
    // The report's grand total sits at F2 (row 1, column 5); make the source cell read it.
    authoredAt(doc, 1, 0).data.content = {kind: "formula", formula: "=F2"};
    doc.results.formulaEvaluations["sheet-1"].push({row: 1, col: 0,
      data: {timeZoneOffsetMinutes: doc.results.evaluation.timeZoneOffsetMinutes, time: doc.results.evaluation.time, randomSeed: doc.results.evaluation.randomSeed}});
    for (const resultAgreement of ["strict", "recompute"] as const) {
      const outcome = loadWorkbookRuntime(json(doc), {...packs, resultAgreement}, () => {});
      expect(outcome.status).toBe("rejected");
      expect(outcome).toEqual({status: "rejected", code: "pivotDependencyCycle", message: "Pivot calculation contains a dependency cycle.", cycle: ["pivot-1", "pivot-1"], readyOrder: []});
    }
  });
});

describe("the cooperative load", () => {
  it("returns the same report as the synchronous load", async () => {
    const runtime = await build([{row: 0, col: 3, input: "=SEQUENCE(3,1)"}, {row: 0, col: 0, input: "=1+1"}]);
    const doc = exported(runtime);
    setFormula(doc, 0, 3, "=SEQUENCE(5,1)");
    const direct = recompute(doc);
    let pauses = 0;
    const cooperative = await startLoadWorkbookRuntime(json(doc), {...packs, resultAgreement: "recompute", preparationScheduler: async () => { pauses++; }}, error => {throw error;}).result;
    if (cooperative.status !== "loaded") throw new Error(JSON.stringify(cooperative));
    expect(pauses).toBeGreaterThan(0);
    const expected = {...NOTHING, changedCells: 3, samples: [
      {sheetId: "sheet-1", row: 0, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 3, col: 3, reason: "changed"}, {sheetId: "sheet-1", row: 4, col: 3, reason: "changed"}]};
    expect(direct.report).toEqual(expected);
    expect(cooperative.report).toEqual(expected);
    expect(json(cooperative.runtime.snapshot().document())).toEqual(json(direct.runtime.snapshot().document()));
    const refused = await startLoadWorkbookRuntime(json(doc), {...packs, preparationScheduler: async () => {}}, error => {throw error;}).result;
    expect(refused).toMatchObject({status: "rejected", code: "invalidDocument"});
  });
});
