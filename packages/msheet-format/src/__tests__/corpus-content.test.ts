import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {projectCorpus} from "./helpers/corpus-projection";
import {CORPUS_WORKBOOKS, corpusCoordinate} from "./helpers/corpus-workbooks";

beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => vi.unstubAllEnvs());
const number = (value: number) => ({kind: "number", value});

it("literals-errors publishes dates, numeric text coercion, boolean coercion and empty-text distinctions", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[1].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.sheets["sheet-1"].cells).toHaveLength(18);
    expect(document.results.cells["sheet-1"]).toHaveLength(18);
    expect(["A1", "A2", "A3", "A4", "A5", "E1", "E2", "E3", "E4", "E5", "E6", "G2"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      number(7), number(0.5), number(45659), "123", true, number(125), number(0), number(2), number(11), true, false, "",
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("G1"))).toBeUndefined();
    expect(["C1", "C2", "C3", "C4"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#VALUE!"}, {kind: "error", type: "#NUM!"},
      {kind: "error", type: "#NAME?", message: "Unknown function: MissingFunction"}, {kind: "error", type: "#DIV/0!"},
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("C5"))).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
    expect(snapshot.cell("sheet-1", corpusCoordinate("C5"))?.source).toBeUndefined();
    expect(snapshot.cell("sheet-1", corpusCoordinate("E7"))?.value).toBe(true);
  } finally {runtime.dispose();}
});
it("refs-names-tables publishes scoped names, totals, LAMBDA and edited dynamic dependencies across three sheets", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[2].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
    expect(Object.keys(snapshot.namedRanges)).toHaveLength(2);
    expect(Object.keys(snapshot.tables)).toEqual(["table-1"]);
    expect(snapshot.tables["table-1"].showTotals).toBe(true);
    expect(document.sheetOrder.map(id => document.sheets[id].cells.length)).toEqual([12, 3, 8]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("H1"))).toMatchObject({input: "10", value: number(10)});
    expect(snapshot.cell("sheet-1", corpusCoordinate("H2"))).toMatchObject({input: "=Report!H1", value: number(10)});
    expect(snapshot.cell("sheet-3", corpusCoordinate("H1"))).toMatchObject({input: "=@Sheet1!H1:H3", value: number(10)});
    expect(snapshot.cell("sheet-1", corpusCoordinate("E4"))?.value).toEqual(number(10));
    expect(snapshot.cell("sheet-2", corpusCoordinate("B1"))?.value).toEqual(number(22));
    expect(["A1", "A2", "A3", "A4", "A6", "C3", "C4"].map(address => snapshot.cell("sheet-3", corpusCoordinate(address))?.value)).toEqual([
      number(27), number(17), number(10), number(10), number(15), number(17), number(9),
    ]);
  } finally {runtime.dispose();}
});
it("spills-cycles publishes array families, blocked spills, newcomer priority, shrunk claims and circular geometry", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[3].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.results.cells["sheet-1"]).toHaveLength(40);
    expect(Object.keys(snapshot.tables)).toEqual(["table-1"]);
    expect(["A1", "B3", "D1", "E2", "G1", "G3", "I1", "I2", "E6", "E7", "G7", "G8"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      number(10), number(20), number(14), number(20), number(1), number(3), number(2), number(1), number(10), number(20), number(1), number(2),
    ]);
    expect(["A6", "D7", "I7"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#SPILL!"}, {kind: "error", type: "#SPILL!"}, {kind: "error", type: "#SPILL!"},
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("G7"))?.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect(snapshot.cell("sheet-1", corpusCoordinate("G9"))).toBeUndefined();
    expect(snapshot.cell("sheet-1", corpusCoordinate("G10"))).toBeUndefined();
    expect(["A13", "B13", "D13", "F13", "F14", "F15"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"},
      {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"},
    ]);
    expect(["F13", "F14", "F15"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.spill)).toEqual([
      {kind: "anchor", height: 3, width: 1}, {kind: "child", anchor: {row: 12, col: 5}}, {kind: "child", anchor: {row: 12, col: 5}},
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("A28"))?.value).toEqual({kind: "error", type: "#SPILL!"});
    expect(snapshot.cell("sheet-1", corpusCoordinate("A28"))?.spill).toBeUndefined();
    expect(snapshot.cell("sheet-1", corpusCoordinate("A29"))?.value).toEqual(number(0));
    expect(snapshot.cell("sheet-1", corpusCoordinate("A29"))?.spill).toEqual({kind: "anchor", height: 4, width: 2});
    expect(["B29", "A30", "B30", "A31", "B31", "A32", "B32"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value))
      .toEqual([number(0), number(0), number(0), number(0), number(0), number(0), number(0)]);
  } finally {runtime.dispose();}
});

it("corpus contains all eight command-built workbooks with literal resource-error counts", () => {
  expect(CORPUS_WORKBOOKS.map(workbook => [workbook.name, workbook.resourceErrors, workbook.resourceSamples])).toEqual([
    ["rich", 1, [{sheetId: "sheet-1", row: 3, col: 0, reason: "resourceLimit"}]],
    ["literals-errors", 0, []], ["refs-names-tables", 0, []], ["spills-cycles", 0, []],
    ["volatile-limits", 1, [{sheetId: "sheet-1", row: 0, col: 7, reason: "resourceLimit"}]],
    ["filters-cf", 0, []], ["pivots", 0, []], ["structural-history", 0, []],
  ]);
});
it("volatile-limits publishes five volatile functions, spilled randomness and the explicit four-cell boundary", async () => {
  const workbook = CORPUS_WORKBOOKS[4], {runtime} = await workbook.create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(workbook.options.calculationLimits).toEqual({maxArrayCells: 4});
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.sheets["sheet-1"].cells).toHaveLength(7);
    expect(document.results.cells["sheet-1"]).toHaveLength(13);
    expect(["A1", "A2", "C1", "A4", "A5", "F1", "H1"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.input)).toEqual([
      "=RAND()", "=RANDBETWEEN(10,20)", "=RANDARRAY(2,2)", "=NOW()", "=TODAY()", "=SEQUENCE(4)", "=SEQUENCE(5)",
    ]);
    expect(["A1", "A2", "C1", "D1", "C2", "D2", "A4", "A5", "F1", "F2", "F3", "F4", "H1"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([
      number(0.7041992351878434), number(10), number(0.829548574751243), number(0.6488635542336851), number(0.253155910409987), number(0.08474534936249256),
      number(45658.004166666666), number(45658), number(1), number(2), number(3), number(4), {kind: "error", type: "#CALC!"},
    ]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("C1"))?.spill).toEqual({kind: "anchor", height: 2, width: 2});
    expect(snapshot.cell("sheet-1", corpusCoordinate("D2"))?.spill).toEqual({kind: "child", anchor: {row: 0, col: 2}});
    expect(snapshot.cell("sheet-1", corpusCoordinate("F1"))?.spill).toEqual({kind: "anchor", height: 4, width: 1});
    expect(snapshot.cell("sheet-1", corpusCoordinate("H2"))).toBeUndefined();
    expect(document.results.formulaEvaluations["sheet-1"].map(entry => [entry.row, entry.col, entry.data.time, entry.data.randomSeed])).toEqual([
      [0, 0, 1735689960000, 1879048192], [0, 2, 1735689960000, 1879048192], [0, 5, 1735689900000, 1610612736],
      [0, 7, 1735689960000, 1879048192], [1, 0, 1735689960000, 1879048192], [3, 0, 1735689960000, 1879048192], [4, 0, 1735689960000, 1879048192],
    ]);
  } finally {runtime.dispose();}
});
it("filters-cf publishes value, custom and cross-sheet conditional-colour filters and settles aggregate dependents into a second filter", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[5].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
    expect(document.sheetOrder.map(id => document.sheets[id].cells.length)).toEqual([25, 1, 3]);
    expect(document.sheetOrder.map(id => document.results.cells[id].length)).toEqual([25, 1, 3]);
    expect(Object.keys(snapshot.tables)).toEqual(["table-1"]);
    expect(snapshot.tables["table-1"].filter?.criteria).toEqual({
      0: {type: "oneOf", values: ["Keep"]},
      1: {type: "compound", operator: "and", criteria: [{type: "greaterThanOrEqual", value: 20}, {type: "lessThanOrEqual", value: 30}]},
      2: {type: "color", target: "bgColor", color: "#0000ff"},
    });
    expect(document.sheets["sheet-1"].conditionalFormats).toHaveLength(1);
    expect(document.sheets["sheet-1"].conditionalFormats?.[0].condition).toEqual({type: "formula", formula: "=C2>Threshold!$A$1"});
    expect(Object.keys(document.sheets["sheet-3"].filters ?? {})).toEqual(["default"]);
    expect(document.sheets["sheet-3"].filters?.default.criteria).toEqual({0: {type: "greaterThan", value: 120}});
    expect(snapshot.sheet("sheet-1").filteredRows).toEqual({1: true, 2: true, 4: true, 6: true});
    expect(snapshot.sheet("sheet-2").filteredRows).toEqual({});
    expect(snapshot.sheet("sheet-3").filteredRows).toEqual({1: true});
    expect(["A7", "B7", "C7"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual(["Keep", number(20), number(1)]);
    expect(["E1", "E2", "E3", "E4"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([number(55), number(55), number(55), number(55)]);
    expect(["E3", "E4"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.input)).toEqual(["=SUBTOTAL(9,B2:B7)", "=AGGREGATE(9,5,B2:B7)"]);
    expect(["A2", "A3"].map(address => snapshot.cell("sheet-3", corpusCoordinate(address))?.value)).toEqual([number(110), number(160)]);
  } finally {runtime.dispose();}
});
it("pivots publishes automatic grouped filtered shares and formula consumers while manual records retain pre-edit values", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[6].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
    expect(document.sheetOrder.map(id => document.sheets[id].cells.length)).toEqual([19, 0, 0]);
    expect(Object.keys(snapshot.tables)).toEqual(["table-1"]);
    expect(Object.keys(document.pivotSources)).toEqual(["pivot-source-1", "pivot-source-2"]);
    expect(Object.keys(document.pivotTables)).toEqual(["pivot-1", "pivot-2"]);
    expect(Object.keys(document.results.pivots)).toEqual(["pivot-1", "pivot-2"]);
    expect(document.pivotSources["pivot-source-1"].refreshPolicy).toBe("onSourceChange");
    expect(document.pivotSources["pivot-source-2"].refreshPolicy).toBe("manual");
    expect(document.pivotTables["pivot-1"].definition.manualGroupings).toEqual([
      {fieldId: "column_1", fieldName: "Areas", groups: [{id: "ab", name: "AB", items: ["A", "B"]}]},
    ]);
    expect(document.pivotTables["pivot-1"].definition.filters).toEqual([{id: "keep", kind: "items", fieldId: "column_2", mode: "include", items: ["Keep"]}]);
    expect(document.pivotTables["pivot-1"].definition.measures).toHaveLength(2);
    expect(document.pivotTables["pivot-1"].definition.measures[1].valueCalculation).toEqual({kind: "percentOfGrandTotal"});
    expect(document.results.pivots["pivot-1"].layout.cells).toHaveLength(12);
    expect(document.results.pivots["pivot-2"].layout.cells).toHaveLength(4);
    expect(["A1", "B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3", "A4", "B4", "C4"].map(address => snapshot.cell("sheet-2", corpusCoordinate(address))?.value)).toEqual([
      "Areas", "Sum", "Share", "AB", number(60), number(0.5), "C", number(60), number(0.5), "Grand Total", number(120), number(1),
    ]);
    expect(snapshot.cell("sheet-3", corpusCoordinate("B2"))?.value).toEqual(number(200));
    expect(["C2", "E1", "E2", "E3"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([number(30), number(120), number(200), number(240)]);
    expect(document.results.pivots["pivot-1"].sourceSnapshot.records).toEqual([
      {column_1: "A", column_2: "Keep", column_3: number(30)}, {column_1: "B", column_2: "Keep", column_3: number(30)},
      {column_1: "C", column_2: "Keep", column_3: number(60)}, {column_1: "C", column_2: "Drop", column_3: number(100)},
    ]);
    expect(document.results.pivots["pivot-2"].sourceSnapshot.records).toEqual([
      {column_1: "A", column_2: "Keep", column_3: number(10)}, {column_1: "B", column_2: "Keep", column_3: number(30)},
      {column_1: "C", column_2: "Keep", column_3: number(60)}, {column_1: "C", column_2: "Drop", column_3: number(100)},
    ]);
    expect(document.results.pivots["pivot-2"].sourceSnapshot.source.revision).toBe(1);
    expect(document.pivotSources["pivot-source-2"].revision).toBe(2);
  } finally {runtime.dispose();}
});
it("structural-history publishes filled sorted moved formulas, rewritten references and row-column-sheet REF results after undo-redo", async () => {
  const {runtime} = await CORPUS_WORKBOOKS[7].create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    // Insert/delete cycles retain grown dimensions; the sibling remains unchanged.
    expect(document.defaultGrid).toEqual({rows: 41, cols: 17});
    expect(document.sheets["sheet-1"]).toMatchObject({gridRows: 41, gridCols: 17});
    expect(document.sheets["sheet-2"]).toMatchObject({gridRows: 40, gridCols: 16});
    expect(document.sheetOrder).toEqual(["sheet-2", "sheet-1"]);
    expect(snapshot.sheets.map(sheet => sheet.name)).toEqual(["Observer", "Ledger"]);
    expect(Object.keys(document.sheets)).toHaveLength(2);
    expect(document.sheets["sheet-3"]).toBeUndefined();
    expect(document.sheetOrder.map(id => document.sheets[id].cells.length)).toEqual([4, 4]);
    expect(document.sheetOrder.map(id => document.results.cells[id].length)).toEqual([4, 4]);
    expect(["D5", "E5", "D6", "E6"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.value)).toEqual([number(1), number(10), number(3), number(30)]);
    expect(["E5", "E6"].map(address => snapshot.cell("sheet-1", corpusCoordinate(address))?.input)).toEqual(["=D5*10", "=D6*10"]);
    expect(snapshot.cell("sheet-1", corpusCoordinate("A1"))).toBeUndefined();
    expect(snapshot.cell("sheet-2", corpusCoordinate("A1"))?.input).toBe("=Ledger!D5");
    expect(snapshot.cell("sheet-2", corpusCoordinate("A1"))?.value).toEqual(number(1));
    expect(["A2", "B1", "C1"].map(address => snapshot.cell("sheet-2", corpusCoordinate(address))?.input)).toEqual(["=#REF!", "=#REF!", "=#REF!"]);
    expect(["A2", "B1", "C1"].map(address => snapshot.cell("sheet-2", corpusCoordinate(address))?.value)).toEqual([
      {kind: "error", type: "#REF!"}, {kind: "error", type: "#REF!"}, {kind: "error", type: "#REF!"},
    ]);
  } finally {runtime.dispose();}
});

it("pivots retains the exact missing-data-field REF message through replay and strict reload", async () => {
  const workbook = CORPUS_WORKBOOKS[6], {runtime, intents} = await workbook.create();
  let reloaded: ReturnType<typeof loadWorkbookRuntime> | undefined;
  try {
    const snapshot = runtime.snapshot();
    expect(snapshot.document().sheets["sheet-1"].cells).toHaveLength(19);
    expect(snapshot.document().results.cells["sheet-1"]).toHaveLength(19);
    expect(snapshot.cell("sheet-1", corpusCoordinate("E4"))?.input).toBe('=GETPIVOTDATA("Missing",Automatic!$A$1)');
    const error = {kind: "error", type: "#REF!", message: 'PivotTable data field "Missing" does not exist.'};
    expect(snapshot.cell("sheet-1", corpusCoordinate("E4"))?.value).toEqual(error);
    const adapter = new RuntimeMsheetFormatAdapter({...workbook.options, resultAgreement: "strict"});
    const exported = await adapter.export(snapshot.document());
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    reloaded = loadWorkbookRuntime(imported.document, {...workbook.options, resultAgreement: "strict"}, failure => {throw failure;});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status !== "loaded") throw new Error(reloaded.message);
    expect(reloaded.runtime.snapshot().cell("sheet-1", corpusCoordinate("E4"))?.value).toEqual(error);
    expect(projectCorpus(reloaded.runtime.snapshot(), workbook.options, intents).sheets["sheet-1"].cells.E4.value).toEqual(error);
  } finally {runtime.dispose(); if (reloaded?.status === "loaded") reloaded.runtime.dispose();}
});

it("structural-history restores exact before and after documents for all ten selected commands", async () => {
  const built = await CORPUS_WORKBOOKS[7].create();
  try {
    expect(built.checkedHistoryCommands).toEqual([
      "range.fill", "sheet.spliceAxis", "sheet.spliceAxis", "range.move", "range.sort",
      "sheet.rename", "sheet.moveBefore", "sheet.delete", "sheet.spliceAxis", "sheet.spliceAxis",
    ]);
  } finally {built.runtime.dispose();}
});
