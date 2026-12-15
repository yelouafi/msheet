import {expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {createWorkbookConditionalFormatEditor} from "../workbook-conditional-format-editor";

// The table design panel commits live (docs/ui-shell.md, "Apply semantics") and the conditional-format rule form
// saves its draft; both rely on the session to decide that repeating the current value is a no-op. Each wrapper they
// commit through must add no history entry and change nothing when it repeats the current value.
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
  expect((await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "Sales"})).status).toBe("committed");
  return session;
}
const tableId = (session: WorkbookSession) => Object.keys(session.snapshot().workbook.tables)[0];

const tableCases: readonly [name: string, run: (session: WorkbookSession) => ReturnType<WorkbookSession["execute"]>][] = [
  ["table rename to its name", session => session.execute({kind: "table.rename", tableId: tableId(session), name: "Sales"})],
  ["banded rows already on", session => session.execute({kind: "table.setStyle", tableId: tableId(session), options: {bandedRows: true}})],
  ["first column already off", session => session.execute({kind: "table.setStyle", tableId: tableId(session), options: {firstColumn: false}})],
  ["total row already hidden", session => session.execute({kind: "table.setTotalsVisible", tableId: tableId(session), visible: false})],
];

it.each(tableCases)("%s adds no history entry", async (_name, run) => {
  const session = await fixture(), before = session.snapshot();
  const outcome = await run(session);
  const after = session.snapshot();
  expect(outcome.status).toBe("unchanged");
  expect(after.history.undoDepth).toBe(before.history.undoDepth);
  expect(after.workbook.document()).toEqual(before.workbook.document());
  session.dispose();
});

it("saving an unchanged conditional-format rule adds no history entry", async () => {
  const session = await fixture(), editor = createWorkbookConditionalFormatEditor(session);
  expect(await editor.dispatchRuleCommand({kind: "addConditionalFormatRule", condition: {type: "cellValue", operator: "greaterThan", value: 15},
    format: {bold: true}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}]})).toBe(true);
  const rule = editor.readPanel()!.allRules[0], before = session.snapshot();
  expect(before.history.undoDepth).toBe(3);
  // The draft a Save of the unchanged rule form sends.
  await editor.dispatchRuleCommand({kind: "updateConditionalFormatRule", ruleId: rule.id,
    condition: {type: "cellValue", operator: "greaterThan", value: 15}, format: {bold: true},
    ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 1}}], stopIfTrue: false});
  const after = session.snapshot();
  expect(after.history.undoDepth).toBe(3);
  expect(after.workbook.document()).toEqual(before.workbook.document());
  editor.dispose(); session.dispose();
});
