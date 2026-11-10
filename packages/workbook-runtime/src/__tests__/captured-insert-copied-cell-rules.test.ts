import {expandRuns} from "./helpers/expand-rule-runs";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

// HEAD 270226e6 accepts the finite-rule oracle on 300 rows; 100 rows hits its
// separate grid-boundary rejection. Both commands still capture only C1:C5.
const sheetId = "sheet-1", options = {rows: 300, cols: 26};
const area = (row: number, endRow = row) => ({start: {row, col: 2}, end: {row: endRow, col: 2}});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw new Error(JSON.stringify(result));
  return result.commit.history;
}
function assertInsertedRules(runtime: WorkbookRuntime, endRow: number) {
  const rules = runtime.snapshot().document().sheets[sheetId].conditionalFormats!;
  expect(rules).toHaveLength(2);
  const [retained, pasted] = rules;
  expect(retained.ranges).toEqual([area(0, 1), area(7, endRow)]);
  expect(pasted.ranges).toEqual([area(2, 6)]);
  expect(pasted.condition).toEqual({type: "formula", formula: "=C4>5"});
  expect(pasted.format).toEqual({bold: true});
  const readModel = runtime.snapshot().serializationReadModel();
  expect(readModel.ruleFormulaRuns({sheetId, ruleId: retained.id, family: "conditionalFormat", maxRuns: 3})).toEqual([
    {range: area(0), formulas: [{formula: "=C2>5", input: "=C2>5"}]},
    {range: area(1), formulas: [{formula: "=C2>5", input: "=C8>5"}]},
    {range: area(7, endRow), formulas: [{formula: "=C2>5", input: "=C9>5"}]},
  ]);
  const instances = expandRuns(runtime.snapshot().ruleFormulaRuns({sheetId, ruleId: pasted.id, family: "conditionalFormat", maxRuns: 5}));
  expect(instances).toEqual([
    {cell: {row: 2, col: 2}, formulas: [{formula: "=C4>5", input: "=C4>5"}]},
    {cell: {row: 3, col: 2}, formulas: [{formula: "=C4>5", input: "=C10>5"}]},
    {cell: {row: 4, col: 2}, formulas: [{formula: "=C4>5", input: "=C11>5"}]},
    {cell: {row: 5, col: 2}, formulas: [{formula: "=C4>5", input: "=C12>5"}]},
    {cell: {row: 6, col: 2}, formulas: [{formula: "=C4>5", input: "=C13>5"}]},
  ]);
  return pasted;
}

it("Insert Copied Cells shifts finite captures from whole rules with the finite-rule command oracle", async () => {
  const whole = createWorkbookRuntime(options, () => {}), finite = createWorkbookRuntime(options, () => {});
  try {
    const pastedRules = [];
    for (const [runtime, ruleEnd, shiftedEnd] of [[whole, 1048575, 1048575], [finite, 99, 104]] as const) {
      await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [area(0, ruleEnd)], condition: {type: "formula", formula: "=C2>5"}, format: {bold: true},
      }});
      const source = runtime.snapshot().captureRange(sheetId, area(0, 4));
      const before = runtime.snapshot().document();
      const history = await commit(runtime, {kind: "range.paste", source, targetSheetId: sheetId, targetStart: {row: 2, col: 2},
        targetPlacement: {kind: "insertCells", shift: "down"}});
      const after = runtime.snapshot().document();
      pastedRules.push(assertInsertedRules(runtime, shiftedEnd));
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
      try {
        expect(loaded.runtime.snapshot().document()).toEqual(after);
        assertInsertedRules(loaded.runtime, shiftedEnd);
      } finally {loaded.runtime.dispose();}
      expect((await runtime.restore(history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(before);
      expect((await runtime.restore(history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(after);
      assertInsertedRules(runtime, shiftedEnd);
    }
    expect(pastedRules).toHaveLength(2);
    // The finite-rule command remains the pre-a2c semantic oracle for the finite capture.
    expect(pastedRules[0]).toEqual(pastedRules[1]);
  } finally {whole.dispose(); finite.dispose();}
});
