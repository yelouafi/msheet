import {expect, it} from "vitest";
import type {ConditionalFormatCondition} from "@msheet/core/types";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const operand = {kind: "formula" as const, formula: "=[@Amount]"};
const cases: {label: string; condition: ConditionalFormatCondition; probe: string; amounts: [string, string]}[] = [
  {label: "comparison", condition: {type: "cellValue", operator: "lessThan", value: operand}, probe: "2", amounts: ["3", "1"]},
  {label: "two operands", condition: {type: "cellValue", operator: "between", value: operand, value2: {kind: "formula", formula: "=[@Amount]+2"}}, probe: "4", amounts: ["3", "7"]},
  {label: "text", condition: {type: "text", operator: "contains", value: {kind: "formula", formula: '=[@Amount]&""'}}, probe: "x3x", amounts: ["3", "7"]},
  {label: "date", condition: {type: "date", operator: "dateBefore", value: operand}, probe: "45002", amounts: ["45003", "45001"]},
];

it.each(cases)("preserves historical $label conditional-format operands through XLSX and later edits", async ({condition, probe, amounts}) => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime({...options, rows: 12, cols: 8}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  const probes = [{row: 2, col: 2}, {row: 5, col: 1}];
  try {
    for (const [row, name, headers, values] of [
      [1, "T", ["Amount", "Probe"], [amounts[0], probe]],
      [4, "U", ["Probe", "Amount"], [probe, amounts[1]]],
    ] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.flatMap((input, i) => [
        {row, col: i + 1, input}, {row: row + 1, col: i + 1, input: values[i]},
      ])});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 2}});
    }
    await commit({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: probes.map(cell => ({start: cell, end: cell})), condition, format: {italic: true}, stopIfTrue: true,
    }});
    await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    const before = runtime.snapshot(), document = before.document();
    const flags = (snapshot: ReturnType<typeof runtime.snapshot>) => probes.map(cell => snapshot.format(sheetId, cell).format?.italic === true);
    expect(flags(before)).toEqual([true, false]);
    const exported = await serializeRuntimeXlsxWorkbook(document, options);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.warnings).toEqual([]);
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(flags(loaded.runtime.snapshot())).toEqual([true, false]);
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 2, col: 1, input: amounts[1]}, {row: 5, col: 2, input: amounts[0]},
      ]})).toMatchObject({status: "committed"});
      expect(flags(loaded.runtime.snapshot())).toEqual([false, true]);
      expect(loaded.runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(2);
      expect(loaded.runtime.snapshot().document().sheets[sheetId].conditionalFormats?.every(rule => rule.stopIfTrue)).toBe(true);
      expect(exported.warnings).toEqual(condition.type === "text" || condition.type === "date" ? [{
        code: "conditional-formats", sheetName: "Sheet1",
        message: "Conditional formats without a matching standard XLSX rule type are exported as equivalent formula rules.",
      }] : []);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
