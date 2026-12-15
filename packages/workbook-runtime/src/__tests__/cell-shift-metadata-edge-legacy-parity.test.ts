import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
// The replacement has no separate canInsertCells API. Validate the same semantic
// command against a detached reconstructed runtime to prove the dry-run outcome.
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {return (await loaded.runtime.execute(command)).status === "committed";} finally {loaded.runtime.dispose();}
}
async function rejects(runtime: WorkbookRuntime, axis: "row" | "column") {
  const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis, operation: "insert",
    range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
  const before = runtime.snapshot(), listener = vi.fn();
  runtime.subscribe(listener);
  expect(await canApply(runtime, command)).toBe(false);
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(command)).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect(runtime.snapshot().revision).toBe(before.revision);
  expect(listener).not.toHaveBeenCalled();
}
it.each(["border", "conditional-format", "data-validation", "named-range"] as const)(
  "rejects insert-cell overflow that would discard edge %s metadata", async owner => {
    const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
    try {
      const edgeRow = owner === "conditional-format" || owner === "data-validation" ? 1048575 : 4;
      const range = {start: {row: edgeRow, col: 1}, end: {row: edgeRow, col: 1}};
      if (owner === "border") await commit(runtime, {kind: "cells.borders", sheetId,
        writes: [{row: 4, col: 1, side: "bottom", style: {color: "#dc2626", width: 1, lineStyle: "solid"}}]});
      else if (owner === "conditional-format") await commit(runtime, {kind: "conditionalFormat.create", sheetId,
        definition: {ranges: [range], condition: {type: "text", operator: "contains", value: "x"}, format: {bold: true}}});
      else if (owner === "data-validation") await commit(runtime, {kind: "dataValidation.create", sheetId,
        definition: {ranges: [range], condition: {kind: "list", source: {kind: "literal", values: ["x"]}}, allowBlank: true, invalidBehavior: "reject"}});
      else await commit(runtime, {kind: "name.setRange", sheetId, name: "EdgeOwner", ...range});
      await rejects(runtime, "row");
    } finally {runtime.dispose();}
  });
it.each([
  {shift: "down", axis: "row", edge: {row: 4, col: 1}},
  {shift: "right", axis: "column", edge: {row: 1, col: 4}},
] as const)("rejects $shift overflow that would discard a worksheet editable range", async ({axis, edge}) => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {
      permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS},
      editableRanges: [{name: "Edge input", ranges: [{start: edge, end: edge}], access: {kind: "open"}}],
    }});
    await rejects(runtime, axis);
  } finally {runtime.dispose();}
});
