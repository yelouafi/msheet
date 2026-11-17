import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook} from "../../runtime";

/** Current authoring path for the original external validation/link fixtures. */
export async function createInteropReferenceWorkbook(kind: "validation" | "hyperlinks") {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const sheetId = "sheet-1", targetId = "sheet-2";
  async function commit(command: WorkbookCommand) {
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw Error(JSON.stringify(result));
  }
  try {
    await commit({kind: "sheet.rename", sheetId, name: kind === "validation" ? "Rules" : "Links"});
    await commit({kind: "sheet.create", name: kind === "validation" ? "Lookup Values" : "Target Sheet"});
    if (kind === "validation") {
      await commit({kind: "cells.write", sheetId: targetId,
        writes: ["Draft", "Approved", "Rejected"].map((input, row) => ({row, col: 0, input}))});
      await commit({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}},
      }});
      await commit({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}], allowBlank: true, invalidBehavior: "reject",
        condition: {kind: "list", source: {kind: "reference", formula: "='Lookup Values'!$A$1:$A$3"}, formulaAnchor: {row: 2, col: 0}},
      }});
    } else {
      await commit({kind: "cells.write", sheetId, writes: ["External link", "Range link", "Named link"].map((input, row) => ({row, col: 0, input}))});
      await commit({kind: "cells.write", sheetId: targetId, writes: [
        {row: 2, col: 1, input: "Range destination"}, {row: 4, col: 2, input: "Named destination"},
      ]});
      await commit({kind: "name.setRange", name: "NamedDestination", sheetId: targetId, start: {row: 4, col: 2}, end: {row: 4, col: 2}});
      await commit({kind: "cells.annotate", sheetId, writes: [
        {row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.com/msheet", tooltip: "Open example", display: "External metadata"}},
        {row: 1, col: 0, hyperlink: {kind: "range", sheetId: targetId, range: {start: {row: 2, col: 1}, end: {row: 3, col: 2}}}},
        {row: 2, col: 0, hyperlink: {kind: "namedRange", name: "NamedDestination"}},
      ]});
    }
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
