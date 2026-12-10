import {expect, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookLoadOptions, type WorkbookRuntime, type WorkbookHistoryChange} from "@msheet/workbook-runtime";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "./rich-encoding-workbook";
import {type CorpusIntents} from "./corpus-projection";

type Entry = readonly [address: string, input: string, intent: string];
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const settings = {locale: "en-US", functionLanguage: ""} as const;
function coordinate(address: string) {
  const match = /^([A-Z]+)([1-9]\d*)$/.exec(address);
  if (!match) throw new Error(`Invalid corpus address: ${address}`);
  let col = 0;
  for (const letter of match[1]) col = col * 26 + letter.charCodeAt(0) - 64;
  return {row: Number(match[2]) - 1, col: col - 1};
}
async function build(run: (commit: (command: WorkbookCommand) => Promise<void>, write: (sheetId: string, entries: readonly Entry[]) => Promise<void>, intents: Record<string, Record<string, string>>, undoRedoLast: () => Promise<void>) => Promise<void>, buildOptions: WorkbookLoadOptions = options, varyRandom = false) {
  vi.useFakeTimers({toFake: ["Date"]});
  const random = vi.spyOn(Math, "random");
  const runtime = createWorkbookRuntime({rows: 40, cols: 16, settings, ...buildOptions}, error => {throw error;});
  const intents: Record<string, Record<string, string>> = {};
  let commandIndex = 0;
  let lastHistory: WorkbookHistoryChange | undefined;
  let lastBefore = runtime.snapshot().document(), lastAfter = lastBefore;
  let lastCommand: WorkbookCommand["kind"] | undefined;
  const checkedHistoryCommands: WorkbookCommand["kind"][] = [];
  const commit = async (command: WorkbookCommand) => {
    // Every command captures explicit inputs, even commands without volatile formulas.
    vi.setSystemTime(1735689600000 + commandIndex++ * 60000);
    random.mockReturnValue(varyRandom ? commandIndex / 16 : 0.25);
    const before = runtime.snapshot().document();
    const outcome = await runtime.execute(command);
    if (outcome.status !== "committed") throw new Error(`Corpus command ${command.kind}: ${JSON.stringify(outcome)}`);
    lastHistory = outcome.commit.history;
    lastBefore = before; lastAfter = runtime.snapshot().document(); lastCommand = command.kind;
  };
  const write = async (sheetId: string, entries: readonly Entry[]) => {
    const sheetIntents = intents[sheetId] ??= {};
    await commit({kind: "cells.write", sheetId, writes: entries.map(([address, input, intent]) => {
      sheetIntents[address] = intent;
      return {...coordinate(address), input};
    })});
  };
  const undoRedoLast = async () => {
    if (!lastHistory || !lastCommand) throw new Error("Missing corpus history");
    expect(lastAfter, `${lastCommand} changes the document`).not.toEqual(lastBefore);
    for (const direction of ["undo", "redo"] as const) {
      const outcome = await runtime.restore(lastHistory, direction);
      if (outcome.status !== "committed") throw new Error(`Corpus ${direction}: ${JSON.stringify(outcome)}`);
      expect(runtime.snapshot().document(), `${lastCommand} ${direction} restores the exact document`).toEqual(direction === "undo" ? lastBefore : lastAfter);
    }
    checkedHistoryCommands.push(lastCommand);
  };
  try {await run(commit, write, intents, undoRedoLast); return {runtime, intents, checkedHistoryCommands};}
  catch (error) {runtime.dispose(); throw error;}
  finally {random.mockRestore(); vi.useRealTimers();}
}

async function literalsErrors() {
  // Typed classic errors are literals without source metadata.
  // FIND/SQRT/division errors have no message;
  // the unknown-function error below exercises the supported message retention.
  return build(async (_commit, write) => {
    await write("sheet-1", [
      ["A1", "007", "Leading zero numeric entry canonicalizes to 7."],
      ["A2", "50%", "Percent entry retains its authored spelling."],
      ["A3", "1/2/2025", "en-US date entry means January 2, 2025."],
      ["A4", "'123", "Apostrophe forces numeric-looking text."],
      ["A5", "TRUE", "Typed boolean."],
      ["C1", '=FIND("z","abc")', "VALUE error from FIND (engine has no message)."],
      ["C2", "=SQRT(-1)", "NUM error from SQRT (engine has no message)."],
      ["C3", "=MissingFunction(1)", "NAME error with unknown-function message."],
      ["C4", "=1/0", "Division by zero."],
      ["E1", "=A4+2", "Text-number arithmetic coerces 123."],
      ["E2", "=SUM(A5)", "SUM ignores a referenced boolean."],
      ["E3", "=A5+1", "Arithmetic coerces TRUE to one."],
      ["E4", '=IF(G1="",11,22)', "Absent G1 compares equal to empty text."],
      ["G2", '=""', "Formula returns empty text rather than an absent cell."],
      ["E5", "=ISBLANK(G1)", "Absent cell is blank."],
      ["E6", "=ISBLANK(G2)", "Empty-text formula is not blank."],
      ["C5", "#N/A", "Typed NA is an error literal (Excel 16.113.3, 2026-10-12)."],
      ["E7", "=ISNA(C5)", "ISNA recognizes the typed NA error literal."],
    ]);
  });
}
async function refsNamesTables() {
  return build(async (commit, write, intents) => {
    await commit({kind: "sheet.create", name: "Inputs"});
    await commit({kind: "sheet.create", name: "Report"});
    await write("sheet-1", [["A1", "5", "Workbook name target."], ["A2", "7", "Second value for reference intersection."],
      ["H1", "10", "Selected reference value; Excel 16.114, 2026-10-20."],
      ["H2", "=Report!H1", "Unselected feedback must not create an implicit-intersection cycle."],
      ["D1", "Item", "Table header."], ["E1", "Amount", "Table measure header."],
      ["D2", "apple", "First table item."], ["E2", "3", "First table amount."],
      ["D3", "pear", "Second table item."], ["E3", "7", "Second table amount."]]);
    await write("sheet-2", [["A1", "13", "Worksheet name target shadows workbook name."],
      ["B1", "=Sheet1!A1+Rate", "Cross-sheet reference plus local Rate."],
      ["B2", "=Sheet1!A2", "Second cross-sheet dependency."]]);
    await commit({kind: "name.setRange", name: "Rate", sheetId: "sheet-1", start: {row: 0, col: 0}});
    await commit({kind: "name.setRange", name: "Rate", sheetId: "sheet-2", start: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: "sheet-2"}});
    await commit({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 3}, end: {row: 2, col: 4}});
    await commit({kind: "table.setColumnTotal", tableId: "table-1", columnId: "column_2", total: {kind: "aggregate", function: "sum"}});
    await commit({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
    intents["sheet-1"].D4 = "Generated totals caption.";
    intents["sheet-1"].E4 = "Generated SUBTOTAL sums the table body.";
    await write("sheet-3", [
      ["A1", "=Inputs!B1+Rate", "Third sheet reads Inputs and workbook Rate."],
      ["A2", "=Inputs!Rate", "Explicit worksheet-qualified name."],
      ["A3", "=SUM(Sales[Amount])", "Structured body reference excludes totals."],
      ["A4", "=Sales[[#Totals],[Amount]]", "Structured totals reference."],
      ["A6", "=LAMBDA(amount,amount*3)(Rate)", "LAMBDA application."],
      ["C3", '=INDIRECT("Inputs!A1")', "Volatile text reference with dynamic dependency."],
      ["C4", "=OFFSET(Sheet1!A1,1,0)", "Volatile offset with dynamic dependency."],
      ["H1", "=@Sheet1!H1:H3", "Select H1 before reading values; unselected H2 refers back here."],
    ]);
    // Edit both referenced targets so INDIRECT/OFFSET must follow their dynamic reads.
    await write("sheet-2", [["A1", "17", "Edited local name and INDIRECT target."]]);
    await write("sheet-1", [["A2", "9", "Edited OFFSET and implicit-intersection target."]]);
  });
}
async function spillsCycles() {
  return build(async (commit, write, intents) => {
    // Unsupported: the parser rejects A1# spill-reference syntax.
    await write("sheet-1", [
      ["A1", "=SEQUENCE(3,2,10,2)", "Two-dimensional sequence with explicit start and step."],
      ["D1", "=FILTER(A1:B3,A1:A3>10)", "FILTER keeps the last two sequence rows."],
      ["G1", "=SORT({3;1;2})", "SORT returns ascending values."],
      ["I1", "=UNIQUE({2;2;1})", "UNIQUE preserves first-occurrence order."],
      ["A6", "=SEQUENCE(2)", "Spill blocked by the literal below."], ["A7", "block", "Literal spill obstruction."],
      ["E7", "block", "Shared obstruction initially blocks two newcomers."],
      ["D7", "={1,2}", "Left newcomer loses the overlap when both become free."],
      ["E6", "={10;20}", "Upper-left newcomer wins shared E7."],
      ["G6", "4", "Initial height of the shrinking spill."],
      ["G7", "=SEQUENCE(G6)", "Spill shrinks from four rows to two after edit."],
      ["J6", "Header", "Table blocks a spill even in its empty body."],
      ["A13", "=B13+1", "First half of two-cell cycle."], ["B13", "=A13+1", "Second half of two-cell cycle."],
      ["D13", "=D13+1", "Self-reference cycle."],
      ["F13", "={1;2;3}+F15", "Circular spill retains three-cell geometry with CYCLE errors."],
    ]);
    await commit({kind: "table.create", sheetId: "sheet-1", name: "Obstacle", start: {row: 5, col: 9}, end: {row: 7, col: 9}});
    await write("sheet-1", [["I7", "=SEQUENCE(1,2)", "Spill into table body is blocked."]]);
    await write("sheet-1", [["E7", "", "Cleared obstruction lets two newcomers compete."], ["G6", "2", "Height edit shrinks and preserves surviving claims."]]);
    // Every generated child has its own readable intent (including circular error children).
    for (const [address, intent] of Object.entries({A2: "Sequence child.", B1: "Sequence child.", B2: "Sequence child.", A3: "Sequence child.", B3: "Sequence child.",
      E1: "Filtered child.", D2: "Filtered child.", E2: "Filtered child.", G2: "Sorted child.", G3: "Sorted child.", I2: "Unique child.",
      G8: "Surviving child of shrunk spill.", F14: "Circular spill child remains CYCLE.", F15: "Circular spill child remains CYCLE."})) intents["sheet-1"][address] = intent;
    intents["sheet-1"].E7 = "Child of the winning upper-left newcomer.";
    // Seed-182 geometry, shifted below the other families: stamp 2 froze A28 as CYCLE;
    // blocked placement now gives SPILL (Excel 16.113.3, 2026-10-12, blocked-self probe).
    await write("sheet-1", [["A29", "=C24:D27*2", "Showing 4x2 spill obstructs A28's natural geometry."]]);
    await write("sheet-1", [["A28", "=UNIQUE(B23:D31)", "Blocked self-reading spill occupies no children; SPILL precedes cycle tie-break."]]);
    Object.assign(intents["sheet-1"], {B29: "Obstructing spill child.", A30: "Obstructing spill child.", B30: "Obstructing spill child.",
      A31: "Obstructing spill child.", B31: "Obstructing spill child.", A32: "Obstructing spill child.", B32: "Obstructing spill child."});
  });
}

const volatileOptions = {...options, calculationLimits: {maxArrayCells: 4}};
// Volatile formulas refresh on each later command; their saved evaluation inputs
// therefore share the final command clock and seed despite separate authoring.
async function volatileLimits() {
  return build(async (_commit, write, intents) => {
    for (const entry of [
      ["A1", "=RAND()", "RAND is authored with a separate command seed."],
      ["A2", "=RANDBETWEEN(10,20)", "RANDBETWEEN is authored with a separate command seed."],
      ["C1", "=RANDARRAY(2,2)", "RANDARRAY spills four independently seeded values."],
      ["A4", "=NOW()", "NOW is authored with a separate command clock."],
      ["A5", "=TODAY()", "TODAY truncates the latest recalculation clock to a date."],
      ["F1", "=SEQUENCE(4)", "Four array cells exactly meet explicit maxArrayCells=4."],
      ["H1", "=SEQUENCE(5)", "Five array cells exceed maxArrayCells=4 by one and record CALC."],
    ] as const) await write("sheet-1", [entry]);
    Object.assign(intents["sheet-1"], {D1: "RANDARRAY child.", C2: "RANDARRAY child.", D2: "RANDARRAY child.",
      F2: "At-limit sequence child.", F3: "At-limit sequence child.", F4: "At-limit sequence child."});
  }, volatileOptions, true);
}
async function filtersCf() {
  return build(async (commit, write) => {
    await commit({kind: "sheet.create", name: "Threshold"});
    await commit({kind: "sheet.create", name: "Settled"});
    await write("sheet-2", [["A1", "4", "Cross-sheet conditional colour threshold."]]);
    await write("sheet-1", [
      ["A1", "Status", "Value-filter header."], ["B1", "Amount", "Custom-filter measure header."], ["C1", "Score", "Conditional-colour filter header."],
      ["A2", "Keep", "Passes value filter; rejected by colour."], ["B2", "10", "Colour-excluded amount."], ["C2", "1", "Below cross-sheet colour threshold."],
      ["A3", "Drop", "Rejected by value filter."], ["B3", "20", "Value-excluded amount."], ["C3", "5", "Would pass colour filter."],
      ["A4", "Keep", "First visible table row."], ["B4", "30", "Visible amount at custom upper bound."], ["C4", "5", "Above cross-sheet threshold."],
      ["A5", "Keep", "Passes value and colour, fails custom filter."], ["B5", "40", "Amount above custom upper bound."], ["C5", "5", "Custom-excluded row has conditional colour."],
      ["A6", "Keep", "Second visible table row."], ["B6", "25", "Second visible amount."], ["C6", "6", "Above cross-sheet threshold."],
      ["A7", "Keep", "Passes value and numeric filters; rejected only by conditional colour."],
      ["B7", "20", "Colour-only excluded amount at custom lower bound."], ["C7", "1", "Below cross-sheet conditional colour threshold."],
      ["E3", "=SUBTOTAL(9,B2:B7)", "SUBTOTAL includes the added row but excludes it by conditional colour."],
      ["E4", "=AGGREGATE(9,5,B2:B7)", "AGGREGATE includes the added row but excludes it by conditional colour."],
      ["E1", "=SUBTOTAL(9,B2:B6)", "SUBTOTAL excludes rows hidden by table filters."],
      ["E2", "=AGGREGATE(9,5,B2:B6)", "AGGREGATE excludes the same filtered rows."],
    ]);
    await commit({kind: "table.create", sheetId: "sheet-1", name: "FilteredSales", start: {row: 0, col: 0}, end: {row: 6, col: 2}});
    await commit({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 1, col: 2}, end: {row: 6, col: 2}}],
      condition: {type: "formula", formula: "=C2>Threshold!$A$1"}, format: {bgColor: "#0000ff"},
    }});
    await write("sheet-3", [["A1", "Settled total", "Second filter header."],
      ["A2", "=Sheet1!E1+Sheet1!E2", "Filtered aggregates are read when the second filter snapshot is applied."],
      ["A3", "=A2+50", "Second-filter survivor after the first filter settles."]]);
    await commit({kind: "filter.set", target: {kind: "range", sheetId: "sheet-3"},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true,
      criteria: {0: {type: "greaterThan", value: 120}}});
    await commit({kind: "filter.set", target: {kind: "table", sheetId: "sheet-1", tableId: "table-1"}, criteria: {
      0: {type: "oneOf", values: ["Keep"]},
      1: {type: "compound", operator: "and", criteria: [{type: "greaterThanOrEqual", value: 20}, {type: "lessThanOrEqual", value: 30}]},
      2: {type: "color", target: "bgColor", color: "#0000ff"},
    }});
  });
}
async function pivots() {
  return build(async (commit, write, intents) => {
    await commit({kind: "sheet.create", name: "Automatic"});
    await commit({kind: "sheet.create", name: "Manual"});
    await write("sheet-1", [["A1", "Region", "Grouping field."], ["B1", "Status", "Pivot report-filter field."], ["C1", "Amount", "Pivot measure."],
      ["A2", "A", "First grouped region."], ["B2", "Keep", "Included record."], ["C2", "10", "Edited after manual capture."],
      ["A3", "B", "Second grouped region."], ["B3", "Keep", "Included grouped record."], ["C3", "30", "Second amount."],
      ["A4", "C", "Ungrouped region."], ["B4", "Keep", "Included ungrouped record."], ["C4", "60", "Ungrouped amount."],
      ["A5", "C", "Filtered region record."], ["B5", "Drop", "Excluded from automatic Pivot."], ["C5", "100", "Excluded automatic amount; retained in manual total."]]);
    await commit({kind: "table.create", sheetId: "sheet-1", name: "PivotSales", start: {row: 0, col: 0}, end: {row: 4, col: 2}});
    await commit({kind: "pivot.create", name: "AutomaticSales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "table", tableId: "table-1", refreshPolicy: "onSourceChange"}, definition: {
        rowFieldIds: ["column_1"], columnFieldIds: [],
        manualGroupings: [{fieldId: "column_1", fieldName: "Areas", groups: [{id: "ab", name: "AB", items: ["A", "B"]}]}],
        filters: [{id: "keep", kind: "items", fieldId: "column_2", mode: "include", items: ["Keep"]}],
        measures: [{id: "sum", sourceFieldId: "column_3", caption: "Sum", summarizeBy: "sum"},
          {id: "share", sourceFieldId: "column_3", caption: "Share", summarizeBy: "sum", valueCalculation: {kind: "percentOfGrandTotal"}}],
      }});
    await commit({kind: "pivot.create", name: "ManualSales", sheetId: "sheet-3", anchor: {row: 0, col: 0},
      source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"}, definition: {
        rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_3", caption: "Sum", summarizeBy: "sum"}],
      }});
    await write("sheet-1", [["E1", '=GETPIVOTDATA("Sum",Automatic!$A$1)', "Automatic GETPIVOTDATA follows source edits."],
      ["E2", '=GETPIVOTDATA("Sum",Manual!$A$1)', "Manual GETPIVOTDATA keeps pre-edit capture."],
      ["E3", "=E1*2", "Automatic Pivot feeds a dependent formula."],
      ["E4", '=GETPIVOTDATA("Missing",Automatic!$A$1)', "REF error retains the exact missing Pivot data-field message."]]);
    await write("sheet-1", [["C2", "30", "Source edit refreshes automatic Pivot but preserves manual snapshot."]]);
    intents["sheet-2"] = {A1: "Automatic grouping caption.", B1: "Automatic sum caption.", C1: "Percent-of-total caption.",
      A2: "Combined A/B group.", B2: "Refreshed group sum.", C2: "Combined group share of filtered grand total.",
      A3: "Ungrouped C member.", B3: "Ungrouped sum excludes Drop.", C3: "Ungrouped share of filtered grand total.",
      A4: "Automatic grand total caption.", B4: "Automatic filtered grand total.", C4: "Automatic total share."};
    intents["sheet-3"] = {A1: "Manual empty corner.", B1: "Manual sum caption.", A2: "Manual grand total caption.", B2: "Manual stale total retains pre-edit values."};
  });
}
async function structuralHistory() {
  return build(async (commit, write, intents, undoRedoLast) => {
    await commit({kind: "sheet.create", name: "Observer"});
    await commit({kind: "sheet.create", name: "Retired"});
    await write("sheet-1", [["A1", "3", "Initial sort record."], ["A2", "1", "Initial smallest sort record."], ["A3", "2", "Initial middle sort record."],
      ["B1", "=A1*10", "Formula seed for fill, move and sort."], ["C1", "99", "Target for later column deletion."]]);
    await write("sheet-3", [["A1", "9", "Deleted-sheet reference target."]]);
    await write("sheet-2", [["A1", "=Sheet1!A1", "Reference follows axis splices, range move and sheet rename."],
      ["A2", "=Sheet1!A2", "Row deletion eventually invalidates this moved reference."],
      ["B1", "=Sheet1!C1", "Column deletion eventually invalidates this moved reference."],
      ["C1", "=Retired!A1", "Sheet deletion invalidates this reference."]]);
    await commit({kind: "range.fill", sheetId: "sheet-1", range: {start: {row: 0, col: 1}, end: {row: 2, col: 1}}, options: {kind: "copy", direction: "down"}});
    await undoRedoLast();
    for (const axis of ["row", "column"] as const) {
      await commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis, operation: "insert", index: 0, count: 1});
      await undoRedoLast();
      await commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis, operation: "delete", index: 0, count: 1});
    }
    await commit({kind: "range.move", sourceSheetId: "sheet-1", sourceRange: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, targetSheetId: "sheet-1", targetStart: {row: 4, col: 3}});
    await undoRedoLast();
    await commit({kind: "range.sort", sheetId: "sheet-1", range: {start: {row: 4, col: 3}, end: {row: 6, col: 5}}, hasHeaders: false, keys: [{kind: "value", col: 3, order: "asc"}]});
    await undoRedoLast();
    await commit({kind: "sheet.rename", sheetId: "sheet-1", name: "Ledger"});
    await undoRedoLast();
    await commit({kind: "sheet.moveBefore", sheetId: "sheet-2", beforeSheetId: "sheet-1"});
    await undoRedoLast();
    await commit({kind: "sheet.delete", sheetId: "sheet-3"});
    await undoRedoLast();
    await commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 5, count: 1});
    await undoRedoLast();
    await commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "delete", index: 5, count: 1});
    await undoRedoLast();
    // Structural REF errors have no message in this engine; rewritten numeric references also guard the result.
    intents["sheet-1"] = {D5: "Smallest sorted value survives row and column deletion.", D6: "Largest sorted value shifts up after row deletion.",
      E5: "Filled formula follows the smallest sorted record through range move.", E6: "Filled formula follows the largest sorted record after row deletion."};
    delete intents["sheet-3"];
  });
}

export const RICH_CORPUS_INTENTS: CorpusIntents = {
  "sheet-1": {A1: "Decimal spelling, bold and number format.", C1: "Canonicalized 007, hyperlink and note.", A2: "Percent literal.", B2: "Boolean literal.", C2: "Apostrophe text literal.",
    E1: "Four-cell SEQUENCE exactly at the array limit.", F1: "Sequence child.", E2: "Sequence child.", F2: "Sequence child.",
    A4: "Five-cell SEQUENCE exceeds the four-cell array limit.", B4: "Division by zero.", A5: "Manual Pivot source header.",
    A6: "Live source edited after manual Pivot capture.", A7: "Second Pivot source amount.", A9: "RAND retains the seed from the separate NOW command.", B9: "NOW retains its own command clock."},
  "sheet-2": {A1: "Empty corner of the manual Pivot layout.", B1: "Manual Pivot measure caption.", A2: "Manual Pivot total caption.", B2: "Manual Pivot retains 3 + 7 despite the source edit."},
};
export interface CorpusWorkbook {
  readonly name: string;
  readonly options: WorkbookLoadOptions;
  readonly resourceErrors: number;
  readonly resourceSamples: readonly {sheetId: string; row: number; col: number; reason: "resourceLimit"}[];
  create(): Promise<{runtime: WorkbookRuntime; intents: CorpusIntents; checkedHistoryCommands?: readonly WorkbookCommand["kind"][]}>;
}
export const CORPUS_WORKBOOKS: readonly CorpusWorkbook[] = [
  {name: "rich", options: RICH_ENCODING_OPTIONS, resourceErrors: 1,
    resourceSamples: [{sheetId: "sheet-1", row: 3, col: 0, reason: "resourceLimit"}],
    create: async () => ({runtime: await createRichEncodingWorkbook(), intents: RICH_CORPUS_INTENTS})},
  {name: "literals-errors", options, resourceErrors: 0, resourceSamples: [], create: literalsErrors},
  {name: "refs-names-tables", options, resourceErrors: 0, resourceSamples: [], create: refsNamesTables},
  {name: "spills-cycles", options, resourceErrors: 0, resourceSamples: [], create: spillsCycles},
  {name: "volatile-limits", options: volatileOptions, resourceErrors: 1, resourceSamples: [{sheetId: "sheet-1", row: 0, col: 7, reason: "resourceLimit"}], create: volatileLimits},
  {name: "filters-cf", options, resourceErrors: 0, resourceSamples: [], create: filtersCf},
  {name: "pivots", options, resourceErrors: 0, resourceSamples: [], create: pivots},
  {name: "structural-history", options, resourceErrors: 0, resourceSamples: [], create: structuralHistory},
];
export {coordinate as corpusCoordinate};
