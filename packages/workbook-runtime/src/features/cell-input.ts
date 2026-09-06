import { createCellDataFromInput } from "@msheet/formula-language";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CellEditor, readStoredCell, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, CellContent, WorkbookSettings } from "../model/workbook";
import { storeValue } from "../model/value";

export interface CellInputWrite { readonly row: number; readonly col: number; readonly input: string; readonly interpretation?: "auto" | "text" }

/** Authored-cell preparation only. The dispatcher must derive calculation from
 * the returned actual changes before publication. No workbook is accessible. */
export function prepareCellInputs(
  cells: CellStore<AuthoredCell>,
  writes: readonly CellInputWrite[],
  settings: Immutable<WorkbookSettings>,
  functionRegistry?: FormulaFunctionRegistryReadView,
) {
  const entries = ownData(writes);
  const editor = new CellEditor<AuthoredCell>(cells);
  let requiredRows = 0;
  let requiredCols = 0;
  for (const entry of entries) {
    if (!entry || typeof entry !== "object" || typeof entry.input !== "string"
      || entry.interpretation !== undefined && entry.interpretation !== "auto" && entry.interpretation !== "text"
      || !Number.isSafeInteger(entry.row) || entry.row < 0 || entry.row >= Number.MAX_SAFE_INTEGER
      || !Number.isSafeInteger(entry.col) || entry.col < 0 || entry.col >= Number.MAX_SAFE_INTEGER) {
      throw new TypeError("Cell input requires text and valid coordinates.");
    }
    requiredRows = Math.max(requiredRows, entry.row + 1);
    requiredCols = Math.max(requiredCols, entry.col + 1);
    const previous = editor.read(entry.row, entry.col);
    const parsed = entry.interpretation === "text" && entry.input !== ""
      ? {input: entry.input, value: entry.input, source: {kind: "text" as const}, format: previous.present ? previous.value.format : undefined}
      : createCellDataFromInput(entry.input, {
      ...settings,
      format: previous.present ? previous.value.format : undefined,
      functionRegistry,
    });
    const content: CellContent = parsed.source?.kind === "formula"
      ? { kind: "formula", formula: parsed.input }
      : {
          kind: "literal", input: parsed.input, value: storeValue(parsed.value),
          ...(parsed.source ? { source: parsed.source } : {}),
        };
    const next = {
      ...(previous.present ? previous.value : {}), content,
      ...(parsed.format ? { format: parsed.format } : {}),
    };
    // Input parsing may remove an inferred percent format. Do not accidentally
    // retain the previous cell's auto-format through the metadata spread.
    if (!parsed.format) delete next.format;
    if (entry.input === "" && Object.keys(next).every(key => key === "content")) {
      editor.delete(entry.row, entry.col);
      continue;
    }
    const owned = ownData(next);
    const original = readStoredCell(cells, entry.row, entry.col);
    editor.set(entry.row, entry.col, original.present && equalData(original.value, owned)
      ? original.value : owned);
  }
  return Object.freeze({ ...editor.finish(), requiredRows, requiredCols });
}
