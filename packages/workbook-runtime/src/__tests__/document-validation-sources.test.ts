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
import { prepareValidationSourceRemoval } from "../features/validation-source-removal";

const registry = createFormulaEnvironment([]), limits = resolveCalculationLimits();
const range = {start: {row: 1, col: 0}, end: {row: 3, col: 0}};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Lists"});
  expect((await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [range], allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "range", sheetId: "sheet-2", range}},
  }})).status).toBe("committed");
  const input = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  return input;
}

it("requires live validation range owners and checks both endpoints without rewriting their order", async () => {
  const input = await fixture();
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  const source = input.sheets["sheet-1"].dataValidationRules[0].condition.source;
  source.range = {start: range.end, end: range.start};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  for (const patch of [{sheetId: "missing"}, {range: {start: {row: 1048576, col: 0}, end: range.end}},
    {range: {start: range.start, end: {row: 3, col: 16384}}}]) {
    const broken = JSON.parse(JSON.stringify(input)); Object.assign(broken.sheets["sheet-1"].dataValidationRules[0].condition.source, patch);
    expect(prepareWorkbookDocument(broken, registry, limits)).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("preserves deleted range tombstones and unresolved symbolic sources", async () => {
  const input = await fixture(), condition = input.sheets["sheet-1"].dataValidationRules[0].condition;
  condition.source = {kind: "range", sheetId: "removed", range, broken: {code: "deletedRange"}};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  condition.source = {kind: "namedRange", name: "NotDefinedYet"};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
});

it("marks deleted validation owners in the same sheet-deletion commit with reloadable history", async () => {
  const input = await fixture(), prepared = prepareWorkbookDocument(input, registry, limits);
  if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
  const coordinator = new CommandCoordinator<WorkbookState, WorkbookCommand>(prepared.state,
    (base, command) => prepareWorkbookCommand(base, command, registry, limits), () => {});
  const before = coordinator.read().state; let publications = 0;
  coordinator.subscribe(() => publications++);
  const deleted = await coordinator.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  expect(deleted.status).toBe("committed"); expect(publications).toBe(1);
  expect(coordinator.read().state.document.sheets["sheet-1"].dataValidationRules?.[0].condition).toMatchObject({source: {sheetId: "sheet-2", broken: {code: "deletedRange"}}});
  const exported = exportWorkbookDocument(coordinator.read().state, createCalculationBudget(limits));
  expect(prepareWorkbookDocument(exported, registry, limits).status).toBe("prepared");
  if (deleted.status !== "committed") throw new Error("Expected commit");
  const after = coordinator.read().state;
  await coordinator.restore(deleted.commit.history, "undo"); expect(coordinator.read().state).toBe(before);
  await coordinator.restore(deleted.commit.history, "redo"); expect(coordinator.read().state).toBe(after);
  expect(() => prepareValidationSourceRemoval([...before.document.sheets["sheet-1"].dataValidationRules!, ...before.document.sheets["sheet-1"].dataValidationRules!],
    "sheet-2", createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("Calculation limit");
});

it("retains inert unresolved hyperlinks without treating them as validation dependencies", async () => {
  const input = await fixture();
  input.sheets["sheet-1"].cells = [{row: 0, col: 0, data: {content: {kind: "literal", input: "", value: null},
    hyperlink: {kind: "range", sheetId: "missing", range: {start: {row: 100, col: 200}, end: {row: 100, col: 200}}}}}];
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
  input.sheets["sheet-1"].cells[0].data.hyperlink = {kind: "namedRange", name: "MissingName"};
  expect(prepareWorkbookDocument(input, registry, limits).status).toBe("prepared");
});
