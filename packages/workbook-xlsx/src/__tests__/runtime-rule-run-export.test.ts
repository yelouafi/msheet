import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, createCalculationBudget, resolveCalculationLimits, CalculationLimitError, type WorkbookCommand} from "@msheet/workbook-runtime";
import {exportBoundConditionalFormat} from "../runtime-xlsx-rule-runs";
import {translateFormulaReferences} from "@msheet/formula-language";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const sheetId = "sheet-1", host = {id: sheetId, name: "Sheet1"};
const area = (row: number, col = 2, endRow = row) => ({start: {row, col}, end: {row: endRow, col}});
it.each(["copy", "update"] as const)("exports accepted dynamic range endpoints after %s without changing CF at any covered cell", async path => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {});
  async function commit(command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
  try {
    const formula = "=SUM(A1:INDEX(A:A,3))>5";
    await commit({kind: "cells.write", sheetId, writes: [0, 1, 2, 3].flatMap(row => [0, 2].map(col => ({row, col, input: "2"})))});
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [area(0, 2, 3)],
      condition: {type: "formula", formula: path === "copy" ? formula : "=A1>5"}, format: {bold: true}}});
    // The unbound dynamic formula already exports; binding it must keep that capability.
    expect((await serializeRuntimeXlsxWorkbook(runtime.snapshot().document())).warnings).toEqual([]);
    await commit({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: area(0, 2, 3), targetStart: {row: 0, col: 4}});
    if (path === "update") {
      const rule = runtime.snapshot().document().sheets[sheetId].conditionalFormats![1];
      expect(rule.formulaBindings).toHaveLength(1);
      await commit({kind: "conditionalFormat.update", sheetId, ruleId: rule.id, definition: {ranges: rule.ranges,
        formulaAnchor: rule.formulaAnchor, condition: {type: "formula", formula}, format: {bold: true}}});
    }
    const before = runtime.snapshot();
    expect(before.sheet(sheetId).conditionalFormats).toHaveLength(2);
    const cells = [2, 4].flatMap(col => [0, 1, 2, 3].map(row => ({row, col})));
    expect(cells).toHaveLength(8);
    const bold = cells.map(cell => before.format(sheetId, cell).format?.bold ?? false);
    expect(bold).toEqual([false, false, false, false, false, false, false, false]);
    const exported = await serializeRuntimeXlsxWorkbook(before.document());
    expect(exported.warnings).toEqual([]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes), loaded = loadWorkbookRuntime(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      // Evaluation of the full-column dynamic endpoint currently yields no
      // bold cells. Also pin every caller's formula so that agreement cannot
      // hide dropped coverage or changed dynamic references.
      const reopened = loaded.runtime.snapshot(), rules = reopened.sheet(sheetId).conditionalFormats!;
      expect(rules).toHaveLength(path === "copy" ? 5 : 2);
      const inputs = cells.map(cell => {
        const matches = rules.filter(rule => rule.ranges.some(range => cell.row >= range.start.row && cell.row <= range.end.row
          && cell.col >= range.start.col && cell.col <= range.end.col));
        expect(matches).toHaveLength(1);
        const rule = matches[0];
        if (rule.condition.type !== "formula") throw Error("Expected formula rule");
        return translateFormulaReferences(rule.condition.formula, cell.row - rule.formulaAnchor!.row, cell.col - rule.formulaAnchor!.col);
      });
      expect(inputs).toEqual(path === "copy" ? [
        "=SUM(A1:INDEX(A:A,3))>5", "=SUM(A2:INDEX(A:A,3))>5", "=SUM(A3:INDEX(A:A,3))>5", "=SUM(A4:INDEX(A:A,3))>5",
        "=SUM(C1:INDEX(C:C,3))>5", "=SUM(C2:INDEX(C:C,3))>5", "=SUM(C3:INDEX(C:C,3))>5", "=SUM(C4:INDEX(C:C,3))>5",
      ] : [
        "=A1>5", "=A2>5", "=A3>5", "=A4>5",
        "=SUM(A1:INDEX(A:A,3))>5", "=SUM(A2:INDEX(A:A,3))>5", "=SUM(A3:INDEX(A:A,3))>5", "=SUM(A4:INDEX(A:A,3))>5",
      ]);
      expect(cells.map(cell => loaded.runtime.snapshot().format(sheetId, cell).format?.bold ?? false)).toEqual(bold);
      expect(runtime.snapshot()).toBe(before);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

// Generate canonical native bindings directly: command-by-command construction
// would test editing cost rather than this adapter's exported-group ceiling.
it.each([
  {count: 65534, distinct: true, groups: 65534},
  {count: 65535, distinct: true, groups: null},
  {count: 65535, distinct: false, groups: 1},
])("bounds exported groups for $count runs (distinct=$distinct)", ({count, distinct, groups}) => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.sheets[sheetId].conditionalFormats = [{id: "r", priority: 0, ranges: [area(0, 2, count - 1)], formulaAnchor: {row: 0, col: 2},
      condition: {type: "formula", formula: "=C1>5"}, format: {bold: true}, formulaBindings: [{formula: "=C1>5",
        bindings: Array.from({length: count}, (_, row) => ({range: area(row), basis: {formula: distinct ? `=$A$${row + 1}>5` : `=C${row + 1}>5`,
          anchor: {row, col: 2}, host, target: host}, transforms: []}))}]}];
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const before = loaded.runtime.snapshot(), view = before.serializationReadModel(), rule = document.sheets[sheetId].conditionalFormats[0];
      expect(view.ruleFormulaRuns({sheetId, ruleId: "r", family: "conditionalFormat", maxRuns: 65535})).toHaveLength(count);
      const exportRule = () => exportBoundConditionalFormat(view, sheetId, rule, new Set(), createCalculationBudget(resolveCalculationLimits()));
      if (groups === null) expect(exportRule).toThrow(new CalculationLimitError("maxMaterializedCells"));
      else {
        const exported = exportRule();
        expect(exported).toHaveLength(groups);
        expect(exported[0].ranges[0]).toEqual(area(0));
        expect(exported[0].condition).toEqual({type: "formula", formula: distinct ? "=$A$1>5" : "=C1>5"});
        if (distinct) expect(exported[65533]).toMatchObject({ranges: [area(65533)], condition: {type: "formula", formula: "=$A$65534>5"}});
        else {expect(exported[0].ranges).toHaveLength(65535); expect(exported[0].ranges[65534]).toEqual(area(65534));}
      }
      expect(loaded.runtime.snapshot()).toBe(before);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}, 30000);
