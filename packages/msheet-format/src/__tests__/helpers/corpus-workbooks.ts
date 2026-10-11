import {vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookLoadOptions, type WorkbookRuntime} from "@msheet/workbook-runtime";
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
async function build(run: (commit: (command: WorkbookCommand) => Promise<void>, write: (sheetId: string, entries: readonly Entry[]) => Promise<void>, intents: Record<string, Record<string, string>>) => Promise<void>) {
  vi.useFakeTimers({toFake: ["Date"]});
  const random = vi.spyOn(Math, "random");
  const runtime = createWorkbookRuntime({rows: 40, cols: 16, settings, ...options}, error => {throw error;});
  const intents: Record<string, Record<string, string>> = {};
  let commandIndex = 0;
  const commit = async (command: WorkbookCommand) => {
    // Every command captures explicit inputs, even commands without volatile formulas.
    vi.setSystemTime(1735689600000 + commandIndex++ * 60000);
    random.mockReturnValue(0.25);
    const outcome = await runtime.execute(command);
    if (outcome.status !== "committed") throw new Error(`Corpus command ${command.kind}: ${JSON.stringify(outcome)}`);
  };
  const write = async (sheetId: string, entries: readonly Entry[]) => {
    const sheetIntents = intents[sheetId] ??= {};
    await commit({kind: "cells.write", sheetId, writes: entries.map(([address, input, intent]) => {
      sheetIntents[address] = intent;
      return {...coordinate(address), input};
    })});
  };
  try {await run(commit, write, intents); return {runtime, intents};}
  catch (error) {runtime.dispose(); throw error;}
  finally {random.mockRestore(); vi.useRealTimers();}
}

async function literalsErrors() {
  // Unsupported: a typed #N/A is text, not an error literal. Ordinary commands
  // cannot author a typed error. FIND/SQRT/division errors have no message;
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
    ]);
  });
}
async function refsNamesTables() {
  return build(async (commit, write, intents) => {
    await commit({kind: "sheet.create", name: "Inputs"});
    await commit({kind: "sheet.create", name: "Report"});
    await write("sheet-1", [["A1", "5", "Workbook name target."], ["A2", "7", "Second value for reference intersection."],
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
    ]);
    // Unsupported: LET is not registered; the parser rejects @ implicit intersection.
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
  create(): Promise<{runtime: WorkbookRuntime; intents: CorpusIntents}>;
}
export const CORPUS_WORKBOOKS: readonly CorpusWorkbook[] = [
  {name: "rich", options: RICH_ENCODING_OPTIONS, resourceErrors: 1,
    resourceSamples: [{sheetId: "sheet-1", row: 3, col: 0, reason: "resourceLimit"}],
    create: async () => ({runtime: await createRichEncodingWorkbook(), intents: RICH_CORPUS_INTENTS})},
  {name: "literals-errors", options, resourceErrors: 0, resourceSamples: [], create: literalsErrors},
  {name: "refs-names-tables", options, resourceErrors: 0, resourceSamples: [], create: refsNamesTables},
  {name: "spills-cycles", options, resourceErrors: 0, resourceSamples: [], create: spillsCycles},
];
export {coordinate as corpusCoordinate};
