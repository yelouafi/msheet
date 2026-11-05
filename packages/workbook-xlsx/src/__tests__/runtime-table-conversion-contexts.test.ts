import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each(["conditional-format", "data-validation", "numeric-validation"] as const)("retains caller-specific %s conversion bindings through XLSX bytes and later edits", async kind => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    for (const [row, name, headers, values] of [[1, "T", ["Amount", "Probe"], ["1", "2"]], [4, "U", ["Probe", "Amount"], ["2", "-1"]]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.flatMap((input, i) => [{row, col: i + 1, input}, {row: row + 1, col: i + 1, input: values[i]}])});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    const ranges = [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 2}}));
    await commit(kind === "numeric-validation"
      ? {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 2}, end: {row: 2, col: 2}}, {start: {row: 5, col: 1}, end: {row: 5, col: 1}}],
        condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "formula", formula: "=[@Amount]"}, formulaAnchor: {row: 2, col: 2}}, allowBlank: false, invalidBehavior: "reject"}}
      : kind === "conditional-format"
      ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=[@Amount]>0"}, format: {italic: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Amount]>0", formulaAnchor: ranges[0].start}, allowBlank: false, invalidBehavior: "reject"}});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const document = runtime.snapshot().document();
    const exported = await serializeRuntimeXlsxWorkbook(document), imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(exported.warnings).toEqual([]); expect(imported.warnings).toEqual([]);
    expect(runtime.snapshot().document()).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const reopened = loaded.runtime;
      if (kind === "conditional-format") {
        expect(reopened.snapshot().format(sheetId, {row: 2, col: 2}).format?.italic).toBe(true);
        expect(reopened.snapshot().format(sheetId, {row: 5, col: 1}).format?.italic).not.toBe(true);
      } else {
        const before = reopened.snapshot();
        expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: "9"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
        expect(reopened.snapshot()).toBe(before);
      }
      expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "7"}, {row: 5, col: 2, input: "3"}]})).toMatchObject({status: "committed"});
      if (kind === "conditional-format") expect(reopened.snapshot().format(sheetId, {row: 5, col: 1}).format?.italic).toBe(true);
      else expect(await reopened.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 1, input: kind === "numeric-validation" ? "1" : "9"}]})).toMatchObject({status: "committed"});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
