import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each([
  {pattern: '0.00"%"', value: 0.125, percent: false},
  {pattern: '0.00\\%', value: 0.125, percent: false},
  {pattern: '0.00_%', value: 0.125, percent: false},
  {pattern: '0.00*%', value: 0.125, percent: false},
  {pattern: '0.00%;0.00', value: -0.125, percent: false},
  {pattern: '0.00%;0.00', value: 0.125, percent: true},
  {pattern: '[>=1]0.00%;0.00', value: 0.125, percent: false},
  {pattern: '[>=1]0.00%;0.00', value: 1.25, percent: true},
  {pattern: '0.00;0.00;0.00;"%"@', value: 0, percent: false},
  {pattern: '0.00\\\\%', value: 0.125, percent: true},
])("uses the active numeric percentage token for $pattern at $value", async ({pattern, value, percent}) => {
  const runtime = createWorkbookRuntime({}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: String(value)}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: pattern}}]})).status).toBe("committed");
    const before = runtime.snapshot(), adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(before.document());
    expect(exported.diagnostics).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const cell = imported.document.sheets[sheetId].cells[0].data;
    expect(cell.content).toMatchObject({kind: "literal", value: {kind: "number", value}, source: {kind: "number", isPercent: percent}});
    expect(cell.format?.displayFormat).toBe(pattern);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
