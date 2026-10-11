import {vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";

export const RICH_ENCODING_OPTIONS = {
  formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
  calculationLimits: {maxArrayCells: 4},
};

/** Command-built oracle shared by native encoding and golden-corpus tests.
 * The caller owns the returned runtime and must dispose it. */
export async function createRichEncodingWorkbook() {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2025-01-01T00:00:00Z"));
  const random = vi.spyOn(Math, "random").mockReturnValue(0.25);
  const runtime = createWorkbookRuntime({rows: 20, cols: 12, settings: {locale: "en-US", functionLanguage: ""}, ...RICH_ENCODING_OPTIONS}, error => {throw error;});
  const sheetId = "sheet-1";
  let time = 1735689600000, randomValue = 0.25;
  const commit = async (command: WorkbookCommand) => {
    vi.setSystemTime(time);
    random.mockReturnValue(randomValue);
    const outcome = await runtime.execute(command);
    if (outcome.status !== "committed") throw new Error(`Fixture command ${command.kind}: ${JSON.stringify(outcome)}`);
  };
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1.50"}, {row: 0, col: 2, input: "007"},
      {row: 1, col: 0, input: "50%"}, {row: 1, col: 1, input: "TRUE"}, {row: 1, col: 2, input: "'123"},
      {row: 0, col: 4, input: "=SEQUENCE(2,2)"},
      {row: 3, col: 0, input: "=SEQUENCE(5)"}, {row: 3, col: 1, input: "=1/0"},
      {row: 4, col: 0, input: "Amount"}, {row: 5, col: 0, input: "3"}, {row: 6, col: 0, input: "7"},
    ]});
    await commit({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true, displayFormat: "0.00"}}]});
    await commit({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 2,
      hyperlink: {kind: "external", target: "https://example.com/oracle", display: "Oracle"},
      note: {author: "Ada", text: "Retain this note"}}]});
    await commit({kind: "sheet.create", name: "Report"});
    await commit({kind: "pivot.create", name: "ManualSummary", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 4, col: 0}, end: {row: 6, col: 0}},
        fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [],
        measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
    // A manual Pivot retains 3 + 7 after its live source changes to 30 + 7.
    await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "30"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 8, col: 0, input: "=RAND()"}]});
    randomValue = 0.75; time = 1735776000000;
    await commit({kind: "cells.write", sheetId, writes: [{row: 8, col: 1, input: "=NOW()"}]});
    randomValue = 0.5; time = 1735862400000;
    await commit({kind: "sheet.setGridlines", sheetId, visible: false});
    return runtime;
  } catch (error) {runtime.dispose(); throw error;}
  finally {random.mockRestore(); vi.useRealTimers();}
}
