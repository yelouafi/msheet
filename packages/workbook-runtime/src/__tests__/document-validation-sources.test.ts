import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookDocument } from "../prepare-workbook-document";
import { prepareWorkbookCommand } from "../prepare-command";
import { exportWorkbookDocument } from "../export-workbook-document";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { CommandCoordinator } from "../internal/command-coordinator";
import type { WorkbookState } from "../model/workbook";
import type { WorkbookCommand } from "../commands";


const registry = createFormulaEnvironment([]), limits = resolveCalculationLimits();
const range = {start: {row: 1, col: 0}, end: {row: 3, col: 0}};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Lists"});
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [range], allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "reference", formula: "=Lists!$A$2:$A$4"}, formulaAnchor: {row: 1, col: 0}},
  }})).status).toBe("committed");
  const input = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  return input;
}

it("requires reference-area syntax and checks both endpoints without rewriting their order", async () => {
  const input = await fixture();
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  const source = input.sheets["sheet-1"].dataValidationRules[0].condition.source;
  source.formula = "=Lists!$A$4:$A$2";
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  for (const formula of ["=Lists!A1048577", "=Lists!XFE1", "=SUM(A1)"]) {
    const broken = JSON.parse(JSON.stringify(input)); broken.sheets["sheet-1"].dataValidationRules[0].condition.source.formula = formula;
    expect(prepareWorkbookDocument(broken, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("preserves deleted range tombstones and unresolved symbolic sources", async () => {
  const input = await fixture(), condition = input.sheets["sheet-1"].dataValidationRules[0].condition;
  condition.source = {kind: "reference", formula: "=#REF!"};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  condition.source = {kind: "namedRange", name: "NotDefinedYet"};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
});

it("marks deleted validation owners in the same sheet-deletion commit with reloadable history", async () => {
  const input = await fixture(), prepared = prepareWorkbookDocument(input, registry, limits);
  if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(prepared.state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  const before = coordinator.read().state;
  const deleted = await coordinator.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  expect(deleted.status).toBe("committed");
  expect(coordinator.read().state.document.sheets["sheet-1"].dataValidationRules?.[0].condition).toMatchObject({source: {kind: "reference", formula: "=#REF!"}});
  const exported = exportWorkbookDocument(coordinator.read().state, createCalculationBudget(limits));
  expect(prepareWorkbookDocument(exported, registry, limits).status).toBe("prepared");
  if (deleted.status !== "committed") throw new Error("Expected commit");
  const after = coordinator.read().state;
  await coordinator.restore(deleted.commit.history, "undo"); expect(coordinator.read().state).toBe(before);
  await coordinator.restore(deleted.commit.history, "redo"); expect(coordinator.read().state).toBe(after);

});

it("retains inert unresolved hyperlinks without treating them as validation dependencies", async () => {
  const input = await fixture();
  input.sheets["sheet-1"].cells = [{row: 0, col: 0, data: {content: {kind: "literal", input: "", value: null},
    hyperlink: {kind: "range", sheetId: "missing", range: {start: {row: 100, col: 200}, end: {row: 100, col: 200}}}}}];
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  input.sheets["sheet-1"].cells[0].data.hyperlink = {kind: "namedRange", name: "MissingName"};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
});
