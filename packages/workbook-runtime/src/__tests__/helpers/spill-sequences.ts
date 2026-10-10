import {expect} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookHistoryChange} from "../../index";
import {runSequence, type HarnessStep} from "./differential-sequence";

const letter = (c: number) => String.fromCharCode(65 + c);
const at = (cell: string) => ({row: Number(cell.slice(1)) - 1, col: cell.charCodeAt(0) - 65});

export const write = (cell: string, input: string, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "cells.write", sheetId, writes: [{...at(cell), input}]});
export const clear = (cell: string, sheetId = "sheet-1"): WorkbookCommand => write(cell, "", sheetId);
/** Cut `from` ("A2" or "A2:B2") and paste it with its top-left cell on `to`. */
export const move = (from: string, to: string, sheetId = "sheet-1"): WorkbookCommand => {
  const [first, last = first] = from.split(":");
  return {kind: "range.move", sourceSheetId: sheetId, sourceRange: {start: at(first), end: at(last)}, targetSheetId: sheetId, targetStart: at(to)};
};
export const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count: 1});
export const undo: HarnessStep = {kind: "@undo"};
export const redo: HarnessStep = {kind: "@redo"};

/** Run the steps on a fresh workbook and read every calculated cell as `value`, `value[HxW]` for an anchor or `value[c]` for a spill child. */
export async function resultsAfter(steps: readonly HarnessStep[], sheetId = "sheet-1"): Promise<Record<string, string>> {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    const undone: WorkbookHistoryChange[] = [], done: WorkbookHistoryChange[] = [];
    for (const step of steps) {
      if (step.kind === "@undo" || step.kind === "@redo") {
        const [from, to, direction] = step.kind === "@undo" ? [done, undone, "undo" as const] : [undone, done, "redo" as const];
        const change = from.pop()!;
        expect((await runtime.restore(change, direction)).status).toBe("committed");
        to.push(change);
        continue;
      }
      const outcome = await runtime.execute(step);
      if (outcome.status !== "committed") throw new Error(`command rejected: ${JSON.stringify(outcome)}`);
      done.push(outcome.commit.history); undone.length = 0;
    }
    const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const out: Record<string, string> = {};
    for (const cell of doc.results.cells[sheetId] as {row: number; col: number; data: {value: unknown; spill?: {kind: string; height?: number; width?: number}}}[]) {
      const v = cell.data.value as {kind?: string; type?: string; value?: unknown} | string | number | boolean | null, s = cell.data.spill;
      const text = v !== null && typeof v === "object" ? (v.kind === "error" ? v.type : String(v.value)) : JSON.stringify(v);
      out[`${letter(cell.col)}${cell.row + 1}`] = `${text}${s?.kind === "anchor" ? `[${s.height}x${s.width}]` : s ? "[c]" : ""}`;
    }
    return out;
  } finally { runtime.dispose(); }
}

/** Every committed step survives strict export->load (a recomputation from the saved claims) and undo/redo restores exact versions. */
export async function expectConsistent(steps: readonly HarnessStep[]): Promise<void> {
  const rejections: string[] = [];
  expect(await runSequence(steps, {rows: 30, cols: 12, sheets: 1, length: 0}, rejections)).toBeNull();
  expect(rejections).toEqual([]);
}

/** A table far from the cells under test: it makes cell writes take the table-aware path. */
export const tableAt = (start: string, end: string, name: string, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "table.create", sheetId, start: at(start), end: at(end), name});

export const copy = (from: string, to: string, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "range.copy", sourceSheetId: sheetId, sourceRange: {start: at(from), end: at(from)}, targetSheetId: sheetId, targetStart: at(to)});
export const fillDown = (range: string, sheetId = "sheet-1"): WorkbookCommand => {
  const [first, last = first] = range.split(":");
  return {kind: "range.fill", sheetId, range: {start: at(first), end: at(last)}, options: {kind: "copy", direction: "down"}} as WorkbookCommand;
};
export const bold = (cell: string, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "cells.formatRanges", sheetId, ranges: [{start: at(cell), end: at(cell)}], format: {bold: true}});
export const clearFormats = (cell: string, sheetId = "sheet-1"): WorkbookCommand =>
  ({kind: "cells.clearFormatting", sheetId, ranges: [{start: at(cell), end: at(cell)}]});
