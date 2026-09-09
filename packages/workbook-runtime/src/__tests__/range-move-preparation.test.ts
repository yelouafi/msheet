import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {prepareRangeMove} from "../prepare-range-move";
import {prepareWorkbookCandidate} from "../prepare-workbook-candidate";
import {createFormulaEnvironment} from "../formula-environment";
import {readStoredCell} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);
const budget = () => createCalculationBudget(limits);
const command = {sourceSheetId: "sheet-1", targetSheetId: "sheet-2", sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 5, col: 2}};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 4, cols: 4}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Target"});
  await runtime.execute({kind: "sheet.create", name: "Refs"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}, {row: 1, col: 0, input: "9"}, {row: 0, col: 1, input: "=A1*2"}]});
  const source = runtime.read().state.document.sheets["sheet-1"].name;
  await runtime.execute({kind: "cells.write", sheetId: "sheet-3", writes: [{row: 0, col: 0, input: `='${source}'!A1`}]});
  await runtime.execute({kind: "name.setRange", name: "Rate", sheetId: "sheet-1", start: {row: 0, col: 0}});
  return runtime;
}
it("prepares moved cells, dependent formulas, direct names and destination growth together", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const work = budget(), result = prepareRangeMove(state, command, registry, limits, new Date(0), work);
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  const settled = prepareWorkbookCandidate(state, result.state, registry, limits, new Date(0), work);
  expect(settled.status).toBe("prepared");
  if (settled.status !== "prepared") throw new Error(JSON.stringify(settled));
  const next = settled.state;
  expect(readStoredCell(next.document.sheets["sheet-1"].cells, 0, 0).present).toBe(false);
  expect(readStoredCell(next.document.sheets["sheet-2"].cells, 5, 2)).toMatchObject({value: {content: {input: "7"}}});
  expect(readStoredCell(next.document.sheets["sheet-1"].cells, 0, 1)).toMatchObject({value: {content: {formula: "=Target!C6*2"}}});
  expect(readStoredCell(next.calculation.cells["sheet-1"], 0, 1)).toMatchObject({value: {value: {kind: "number", value: 14}}});
  expect(readStoredCell(next.calculation.cells["sheet-3"], 0, 0)).toMatchObject({value: {value: {kind: "number", value: 7}}});
  expect(Object.values(next.document.namedRanges).find(name => name.name === "Rate")).toMatchObject({sheetId: "sheet-2", start: {row: 5, col: 2}});
  expect(next.document.sheets["sheet-2"].gridRows).toBe(6);
  expect(runtime.read().state).toBe(state);
});
it("uses one captured source for overlapping moves and leaves exact self moves unchanged", async () => {
  const runtime = await fixture(), state = runtime.read().state;
  const result = prepareRangeMove(state, {...command, targetSheetId: "sheet-1", sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetStart: {row: 1, col: 0}}, registry, limits, new Date(0), budget());
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  const cells = result.state.document.sheets["sheet-1"].cells;
  expect(readStoredCell(cells, 0, 0).present).toBe(false);
  expect(readStoredCell(cells, 1, 0)).toMatchObject({value: {content: {input: "7"}}});
  expect(readStoredCell(cells, 2, 0)).toMatchObject({value: {content: {input: "9"}}});
  expect(prepareRangeMove(state, {...command, targetSheetId: "sheet-1", targetStart: {row: 0, col: 0}}, registry, limits, new Date(0), budget())).toEqual({status: "unchanged"});
});
it("rejects partial dependencies and work exhaustion without changing the workbook", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 1, input: "=SUM(A1:A2)"}]});
  const state = runtime.read().state;
  expect(prepareRangeMove(state, command, registry, limits, new Date(0), budget())).toMatchObject({status: "rejected", code: "invalidRangeMove"});
  expect(prepareRangeMove(state, command, registry, limits, new Date(0), createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read().state).toBe(state);
});

it("normalizes a moved table header and rewrites dependent structured references before calculation", async () => {
  const {FORMULA_FUNCTION_PACK: aggregates} = await import("@msheet/formula-pack-aggregates");
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Target"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Revenue"}, {row: 0, col: 1, input: "=SUM(Sales[Amount])"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 5, col: 2, input: "Amount"}, {row: 6, col: 2, input: "10"}]});
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-2", name: "Sales", start: {row: 5, col: 2}, end: {row: 6, col: 2}})).status).toBe("committed");
  const state = runtime.read().state;
  const result = prepareRangeMove(state, command, createFormulaEnvironment([aggregates]), limits, new Date(0), budget());
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  expect(result.state.document.tables["table-1"].columns[0].name).toBe("Revenue");
  expect(readStoredCell(result.state.document.sheets["sheet-1"].cells, 0, 1)).toMatchObject({value: {content: {formula: "=SUM(Sales[Revenue])"}}});
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 0, 1)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  expect(runtime.read().state).toBe(state);
});
it("updates configured total references without turning automatic rewrites into manual overrides", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.create", sheetId: "sheet-3", name: "Sales", start: {row: 1, col: 1}, end: {row: 2, col: 1}});
  await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  const columnId = runtime.read().state.document.tables["table-1"].columns[0].id;
  const source = runtime.read().state.document.sheets["sheet-1"].name;
  expect((await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId,
    total: {kind: "formula", formula: `='${source}'!A1`}})).status).toBe("committed");
  const state = runtime.read().state;
  expect(state.document.tables["table-1"].columns[0].totalOverride).toBeUndefined();
  const result = prepareRangeMove(state, command, registry, limits, new Date(0), budget());
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  const column = result.state.document.tables["table-1"].columns[0];
  expect(column.total?.customFormula).toBe("=Target!C6");
  expect(column.totalOverride).toBeUndefined();
  expect(readStoredCell(result.state.calculation.cells["sheet-3"], 3, 1)).toMatchObject({value: {value: {kind: "number", value: 7}}});
  const direct = prepareRangeMove(state, {...command, targetSheetId: "sheet-3", targetStart: {row: 3, col: 1}}, registry, limits, new Date(0), budget());
  expect(direct.status).toBe("prepared");
  if (direct.status !== "prepared") throw new Error(JSON.stringify(direct));
  expect(direct.state.document.tables["table-1"].columns[0].totalOverride).toMatchObject({kind: "literal", input: "7"});
  expect(readStoredCell(direct.state.calculation.cells["sheet-3"], 3, 1)).toMatchObject({value: {value: {kind: "number", value: 7}}});
  expect(runtime.read().state).toBe(state);
});

it.each(["manual", "onSourceChange"] as const)("settles moved Pivot sources under %s refresh policy", async refreshPolicy => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "sheet.create", name: "Destination"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const state = runtime.read().state, previous = state.calculation.pivots["pivot-1"], work = budget();
  const result = prepareRangeMove(state, {...command, targetSheetId: "sheet-3",
    sourceRange: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}, registry, limits, new Date(0), work);
  expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw new Error(JSON.stringify(result));
  const settled = prepareWorkbookCandidate(state, result.state, registry, limits, new Date(0), work);
  expect(settled.status).toBe("prepared");
  if (settled.status !== "prepared") throw new Error(JSON.stringify(settled));
  const next = settled.state, source = next.document.pivotSources["pivot-source-1"], current = next.calculation.pivots["pivot-1"];
  expect(source).toMatchObject({kind: "range", sheetId: "sheet-3", range: {start: {row: 5, col: 2}, end: {row: 7, col: 3}},
    fieldIds: ["group", "amount"], revision: state.document.pivotSources["pivot-source-1"].revision + 1});
  expect(current.layout).toEqual(previous.layout);
  if (refreshPolicy === "manual") {
    expect(current).toBe(previous);
    expect(current.sourceRevision).toBe(source.revision - 1);
  } else {
    expect(current).not.toBe(previous);
    expect(current.sourceRevision).toBe(source.revision);
    expect(current.sourceSnapshot.source).toMatchObject({sheetId: "sheet-3"});
  }
  expect(runtime.read().state).toBe(state);
});

it("publishes public moves once and restores exact workbook versions through undo and redo", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "range.move", ...command});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error(JSON.stringify(result));
  const after = runtime.read().state;
  expect(publications).toBe(1);
  expect(readStoredCell(after.calculation.cells["sheet-1"], 0, 1)).toMatchObject({value: {value: {kind: "number", value: 14}}});
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.read().state).toBe(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.read().state).toBe(after);
});
it("retires vacated batch inputs and validates the final move destination", async () => {
  const make = async () => {const runtime = new WorkbookRuntime({}, () => {}); await runtime.execute({kind: "sheet.create", name: "Target"}); return runtime;};
  const rule = {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    condition: {kind: "number" as const, mode: "decimal" as const, operator: "greaterThan" as const, operand: {kind: "literal" as const, value: 100}},
    allowBlank: false, invalidBehavior: "reject" as const};
  const runtime = await make();
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]},
    {kind: "range.move", ...command}, {kind: "dataValidation.create", sheetId: "sheet-1", definition: rule},
  ]});
  expect(result.status).toBe("committed");
  const rejectedRuntime = await make(), before = rejectedRuntime.read();
  let publications = 0; rejectedRuntime.subscribe(() => publications++);
  const rejected = await rejectedRuntime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]},
    {kind: "range.move", ...command}, {kind: "dataValidation.create", sheetId: "sheet-2", definition: {...rule,
      ranges: [{start: command.targetStart, end: command.targetStart}]}},
  ]});
  expect(rejected).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(rejectedRuntime.read()).toBe(before);
  expect(publications).toBe(0);
});


it("avoids empty-move publications while retaining blank reference updates and destination clearing", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Target"});
  const before = runtime.read(); let publications = 0; runtime.subscribe(() => publications++);
  expect((await runtime.execute({kind: "range.move", ...command})).status).toBe("unchanged");
  expect(runtime.read()).toBe(before); expect(publications).toBe(0);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "=A1"}]});
  expect((await runtime.execute({kind: "range.move", ...command})).status).toBe("committed");
  expect(readStoredCell(runtime.read().state.document.sheets["sheet-1"].cells, 0, 1)).toMatchObject({value: {content: {formula: "=Target!C6"}}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 5, col: 2, input: "99"}]});
  expect((await runtime.execute({kind: "range.move", ...command})).status).toBe("committed");
  expect(readStoredCell(runtime.read().state.document.sheets["sheet-2"].cells, 5, 2).present).toBe(false);
});
