import {expect, it} from "vitest";
import type {ConditionalFormatCondition, Worksheet} from "@msheet/core/types";
import {CoreDifferentialStyleRegistry, stateConditionalFormatsToCore} from "../xlsx-codec-cells-styles";
import {WarningBag} from "../xlsx-codec-shared";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each([["=C1>5", undefined], ["=C1>5", 200000], ["=C2>5", undefined], ["=C2>5", 200000]] as const)("L15 exports canonical finite %s with the correct rule population (maxCellReads=%s)", async (formula, maxCellReads) => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26, ...(maxCellReads === undefined ? {} : {calculationLimits: {maxCellReads}})}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
  try {
    await commit({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 2}, end: {row: 9, col: 2}}], condition: {type: "formula", formula}, format: {bold: true},
    }});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: formula === "=C1>5" ? 19 : 2, count: 1});
    const before = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document());
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    const rules = decoded.workbook.sheets[0].conditionalFormats!;
    if (formula === "=C1>5") {
      expect(rules).toHaveLength(1);
      expect(rules[0].ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 9, col: 2}}]);
      expect(rules[0].condition).toEqual({type: "formula", expression: "C1>5"});
    } else {
      expect(rules).toHaveLength(9);
      expect(rules.map(r => [r.ranges, r.condition])).toEqual([
        [[{start: {row: 0, col: 2}, end: {row: 0, col: 2}}], {type: "formula", expression: "C2>5"}],
        [[{start: {row: 1, col: 2}, end: {row: 1, col: 2}}], {type: "formula", expression: "#REF!>5"}],
        [[{start: {row: 2, col: 2}, end: {row: 2, col: 2}}], {type: "formula", expression: "C4>5"}],
        [[{start: {row: 3, col: 2}, end: {row: 3, col: 2}}], {type: "formula", expression: "C5>5"}],
        [[{start: {row: 4, col: 2}, end: {row: 4, col: 2}}], {type: "formula", expression: "C6>5"}],
        [[{start: {row: 5, col: 2}, end: {row: 5, col: 2}}], {type: "formula", expression: "C7>5"}],
        [[{start: {row: 6, col: 2}, end: {row: 6, col: 2}}], {type: "formula", expression: "C8>5"}],
        [[{start: {row: 7, col: 2}, end: {row: 7, col: 2}}], {type: "formula", expression: "C9>5"}],
        [[{start: {row: 8, col: 2}, end: {row: 8, col: 2}}], {type: "formula", expression: "C10>5"}],
      ]);
    }
    expect(exported.warnings).toEqual([]);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});


it.each([false, true])("rebases unbound CF after clearing its anchor (insert=%s)", async insert => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: insert ? 2 : 1, col: 1, input: "10"}]});
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "formula", formula: "=B2>5"}, format: {bold: true}}});
    if (insert) await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    await commit({kind: "conditionalFormat.clearRanges", sheetId, ranges: [{start: {row: insert ? 1 : 0, col: 0}, end: {row: insert ? 1 : 0, col: 0}}]});
    const before = runtime.snapshot(), rules = before.document().sheets[sheetId].conditionalFormats!;
    expect(rules).toHaveLength(1); expect(rules[0].formulaBindings).toBeUndefined();
    expect(rules[0].formulaAnchor).toEqual({row: insert ? 1 : 0, col: 0});
    expect(before.format(sheetId, {row: insert ? 2 : 1, col: 0}).format?.bold).toBe(insert ? true : undefined);
    expect(before.format(sheetId, {row: insert ? 3 : 2, col: 0}).format?.bold).toBeUndefined();
    const exported = await serializeRuntimeXlsxWorkbook(before.document()), decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].conditionalFormats).toHaveLength(1);
    expect(decoded.workbook.sheets[0].conditionalFormats![0]).toMatchObject({
      ranges: [{start: {row: insert ? 2 : 1, col: 0}, end: {row: insert ? 3 : 2, col: 0}}],
      condition: {type: "formula", expression: insert ? "B4>5" : "B3>5"},
    });
    expect(exported.warnings).toEqual([]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes), loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().format(sheetId, {row: insert ? 2 : 1, col: 0}).format?.bold).toBe(insert ? true : undefined);
      expect(loaded.runtime.snapshot().format(sheetId, {row: insert ? 3 : 2, col: 0}).format?.bold).toBeUndefined();
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it.each([false, true])("rebases multi-area CF from an anchor outside its first area and warns on irreversible translation (%s)", async irreversible => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    const ranges = [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}, {start: {row: 0, col: 2}, end: {row: 1, col: 2}}];
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges, formulaAnchor: {row: 0, col: 2},
      condition: {type: "formula", formula: irreversible ? "=B1>5" : "=D1>5"}, format: {bold: true}}})).status).toBe("committed");
    const before = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document()), decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1); expect(decoded.workbook.sheets[0].conditionalFormats).toHaveLength(1);
    expect(decoded.workbook.sheets[0].conditionalFormats![0]).toMatchObject({ranges, condition: {type: "formula", expression: irreversible ? "#REF!>5" : "B1>5"}});
    expect(exported.warnings).toEqual(irreversible ? [{code: "conditional-formats", sheetName: "Sheet1",
      message: "Conditional-format formulas lose references when rebased to the XLSX bounding-box anchor; caller-specific results may change. Save as .msheet to preserve these references."}] : []);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("exports updated off-start CF operands at D1 and E1 without reference loss", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
  try {
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 2}, end: {row: 3, col: 4}}], formulaAnchor: {row: 0, col: 4},
      condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula: "=E2"}}, format: {bold: true}}});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 2, count: 1});
    const rule = runtime.snapshot().document().sheets[sheetId].conditionalFormats![0];
    await commit({kind: "conditionalFormat.update", sheetId, ruleId: rule.id, definition: {ranges: rule.ranges, formulaAnchor: rule.formulaAnchor,
      condition: {type: "cellValue", operator: "between", value: {kind: "formula", formula: "=E2"}, value2: {kind: "formula", formula: "=B1"}}, format: {bold: true}}});
    const before = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document()), decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    const rules = decoded.workbook.sheets[0].conditionalFormats!;
    expect(rules).toHaveLength(9);
    expect(rules.slice(0, 3).map(r => [r.ranges, r.condition])).toEqual([
      [[{start: {row: 0, col: 2}, end: {row: 0, col: 2}}], {type: "cellValue", operator: "between", value: {kind: "formula", expression: "C2"}, value2: {kind: "formula", expression: "#REF!"}}],
      [[{start: {row: 0, col: 3}, end: {row: 0, col: 3}}], {type: "cellValue", operator: "between", value: {kind: "formula", expression: "D2"}, value2: {kind: "formula", expression: "A1"}}],
      [[{start: {row: 0, col: 4}, end: {row: 0, col: 4}}], {type: "cellValue", operator: "between", value: {kind: "formula", expression: "E2"}, value2: {kind: "formula", expression: "B1"}}],
    ]);
    expect(exported.warnings).toEqual([]); expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});


it("rebases every formula-bearing CF operand and threshold in the adapter", () => {
  const formula = {kind: "formula" as const, formula: "=B2"};
  const conditions: ConditionalFormatCondition[] = [
    {type: "cellValue", operator: "between", value: formula, value2: {kind: "formula", formula: "=C3"}},
    {type: "text", operator: "contains", value: formula},
    {type: "date", operator: "dateBefore", value: formula},
    {type: "colorScale", minColor: "#ff0000", midColor: "#ffff00", maxColor: "#00ff00",
      min: {type: "formula", value: formula}, mid: {type: "formula", value: formula}, max: {type: "formula", value: formula}},
    {type: "dataBar", color: "#ff0000", min: {type: "formula", value: formula}, max: {type: "formula", value: formula}},
    {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "formula", value: formula}, {type: "percent", value: formula}]},
  ];
  expect(conditions).toHaveLength(6);
  const sheet: Worksheet = {id: "sheet-1", name: "Sheet1", cells: {}, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {},
    conditionalFormats: conditions.map((condition, i) => ({id: `r${i}`, priority: i, ranges: [{start: {row: 2, col: 1}, end: {row: 3, col: 1}}],
      formulaAnchor: {row: 0, col: 0}, condition, format: {}}))};
  const before = JSON.stringify(sheet), warnings = new WarningBag();
  const rules = stateConditionalFormatsToCore(sheet, warnings, new CoreDifferentialStyleRegistry());
  expect(rules).toHaveLength(6);
  expect(rules.map(r => r.condition)).toEqual([
    {type: "cellValue", operator: "between", value: {kind: "formula", expression: "C4"}, value2: {kind: "formula", expression: "D5"}},
    {type: "text", operator: "contains", value: {kind: "formula", expression: "C4"}},
    {type: "date", operator: "dateBefore", value: {kind: "formula", expression: "C4"}},
    {type: "colorScale", minColor: "#ff0000", midColor: "#ffff00", maxColor: "#00ff00",
      min: {type: "formula", expression: "C4"}, mid: {type: "formula", expression: "C4"}, max: {type: "formula", expression: "C4"}},
    {type: "dataBar", color: "#ff0000", min: {type: "formula", expression: "C4"}, max: {type: "formula", expression: "C4"}, showValue: true},
    {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "formula", expression: "C4", inclusive: true}, {type: "percent", value: {kind: "formula", expression: "C4"}, inclusive: true}], reverse: false, showValue: true},
  ]);
  expect(warnings.values()).toEqual([{code: "conditional-formats", sheetName: "Sheet1",
    message: "Conditional formats without a matching standard XLSX rule type are exported as equivalent formula rules."}]);
  expect(JSON.stringify(sheet)).toBe(before);
});

it("does not report reference loss for reversible lowercase CF references with an existing error", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 2, col: 0}, end: {row: 3, col: 0}}], formulaAnchor: {row: 0, col: 0},
      condition: {type: "formula", formula: "=b2+#REF!"}, format: {bold: true},
    }})).status).toBe("committed");
    const before = runtime.snapshot(), exported = await serializeRuntimeXlsxWorkbook(before.document()), decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    expect(decoded.workbook.sheets[0].conditionalFormats).toHaveLength(1);
    expect(decoded.workbook.sheets[0].conditionalFormats![0].condition).toEqual({type: "formula", expression: "B4+#REF!"});
    expect(exported.warnings).toEqual([]);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
