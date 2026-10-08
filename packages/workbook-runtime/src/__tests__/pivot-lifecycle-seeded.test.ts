import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { loadWorkbookRuntime } from "@msheet/workbook-runtime";
import type { WorkbookCommand } from "../commands";
import type { ReversibleChange } from "../internal/version-store";
import { readStoredCell } from "../internal/cell-store";
import type { GeneratedCell } from "../model/generated-sheet";
import type { CalculatedCell } from "../model/workbook";

type Model = {values: number[]; captured: number[]; aggregation: "sum" | "average"; policy: "manual" | "onSourceChange"; row: number; name: string; resultRevision: number};
const definition = (aggregation: Model["aggregation"]) => ({rowFieldIds: [], columnFieldIds: [], filters: [],
  measures: [{id: "total", sourceFieldId: "amount", caption: "Total", summarizeBy: aggregation}]});
const source = (policy: Model["policy"]) => ({kind: "range" as const, sheetId: "sheet-1",
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: policy});

it.each([7, 91, 2026])("matches an independent lifecycle model through mixed commands and history (seed %i)", async seed => {
  const runtime = new WorkbookRuntime({rows: 12, cols: 12}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
  ]});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source: source("manual"), definition: definition("sum")});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
    {row: 0, col: 9, input: "=B2+B6"}, {row: 1, col: 9, input: "=J1*2"},
  ]});
  let model: Model = {values: [3, 7], captured: [3, 7], aggregation: "sum", policy: "manual", row: 0, name: "Report", resultRevision: 1};
  type History = {change: ReversibleChange; before: Model; after: Model; beforeState: ReturnType<typeof runtime.read>["state"]; afterState: ReturnType<typeof runtime.read>["state"]};
  const undo: History[] = [], redo: History[] = [];
  const retained: {state: History["beforeState"]; serialized: string}[] = [];
  let notifications = 0; runtime.subscribe(() => notifications++);
  const random = () => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed;};
  const verify = () => {
    const state = runtime.read().state;
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(loaded.status, `reload: ${JSON.stringify(loaded.status === "rejected" ? loaded : {})}`).toBe("loaded");
    if (loaded.status === "loaded") expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
    const expected = model.captured.reduce((sum, value) => sum + value, 0) / (model.aggregation === "average" ? model.captured.length : 1);
    expect(state.document.pivotTables["pivot-1"]).toMatchObject({name: model.name, anchor: {row: model.row, col: 0}});
    expect(state.document.pivotSources["pivot-source-1"].refreshPolicy).toBe(model.policy);
    expect(state.calculation.pivots["pivot-1"].resultRevision).toBe(model.resultRevision);
    expect(state.calculation.pivots["pivot-1"].sourceSnapshot.records.map(record => record.amount)).toEqual(model.captured.map(value => ({kind: "number", value})));
    expect(readStoredCell<GeneratedCell>(state.calculation.generated["sheet-2"].cells, model.row + 1, 1)).toMatchObject({value: {value: {kind: "number", value: expected}}});
    for (const row of [0, 1]) expect(readStoredCell<CalculatedCell>(state.calculation.cells["sheet-2"], row, 9)).toMatchObject({value: {value: {kind: "number", value: expected * (row + 1)}}});
  };
  for (let step = 0; step < 100; step++) {
    const sampled = (random() >>> 16) % 10;
    const operation = step === 80 ? 8 : step === 81 ? 9 : sampled, before = model, beforeState = runtime.read().state, oldNotifications = notifications;
    if ((operation === 8 && undo.length) || (operation === 9 && redo.length)) {
      const reverse = operation === 8, item = (reverse ? undo : redo).pop()!;
      expect(await runtime.restore(item.change, reverse ? "undo" : "redo")).toMatchObject({status: "committed"});
      model = reverse ? item.before : item.after;
      expect(runtime.read().state).toBe(reverse ? item.beforeState : item.afterState);
      (reverse ? redo : undo).push(item);
      expect(notifications).toBe(oldNotifications + 1); verify(); continue;
    }
    let next: Model = {...model, values: [...model.values], captured: [...model.captured]};
    let command: WorkbookCommand;
    let changed = true, rejected = false;
    const refresh = () => {next.captured = [...next.values]; next.resultRevision++;};
    switch (operation) {
      case 0:
      case 1: {
        const index = random() % 2, value = (random() >>> 16) % 30;
        command = {kind: "cells.write", sheetId: "sheet-1", writes: [{row: index + 1, col: 0, input: String(value)}]};
        changed = next.values[index] !== value; next.values[index] = value;
        if (changed && next.policy === "onSourceChange") refresh();
        break;
      }
      case 2:
        command = {kind: "pivot.refresh", pivotIds: ["pivot-1"]}; refresh(); break;
      case 3:
        next.aggregation = next.aggregation === "sum" ? "average" : "sum";
        command = {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: definition(next.aggregation)}]};
        // A manual definition edit recalculates the published capture; it is
        // not a request to replace that capture with current worksheet data.
        if (next.policy === "onSourceChange") refresh(); else next.resultRevision++;
        break;
      case 4:
        next.policy = next.policy === "manual" ? "onSourceChange" : "manual";
        command = {kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: source(next.policy)}]}; refresh(); break;
      case 5:
        next.row = next.row === 0 ? 4 : 0;
        command = {kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: next.row, col: 0}}]}; break;
      case 6:
        next.name = `Report ${step}`; command = {kind: "pivot.rename", pivotId: "pivot-1", name: next.name}; break;
      case 7:
        command = {kind: "cells.write", sheetId: "sheet-2", writes: [{row: next.row + 1, col: 1, input: "overwrite"}]}; rejected = true; break;
      default:
        command = {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition(next.aggregation), rowFieldIds: ["missing"]}}]}; rejected = true;
    }
    const result = await runtime.execute(command);
    expect(result.status, `step ${step}, ${command.kind}`).toBe(rejected ? "rejected" : changed ? "committed" : "unchanged");
    if (result.status === "committed") {
      model = next; redo.length = 0;
      undo.push({change: result.commit.history, before, after: model, beforeState, afterState: runtime.read().state});
      retained.push({state: beforeState, serialized: JSON.stringify(beforeState)});
      expect(notifications).toBe(oldNotifications + 1);
    } else {
      expect(runtime.read().state).toBe(beforeState); expect(notifications).toBe(oldNotifications);
    }
    verify();
  }
  for (const retainedVersion of retained) expect(JSON.stringify(retainedVersion.state)).toBe(retainedVersion.serialized);
});
