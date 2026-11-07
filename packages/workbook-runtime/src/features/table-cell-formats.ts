import {readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableCellStyle, resolveSpreadsheetTableCellFormat } from "@msheet/core/table-cell-style";
import { normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import type { SpreadsheetTable } from "@msheet/core/types";
import { CellEditor, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Make implicit table fills/font emphasis durable without flattening dynamic
 * conditional formats or changing content/annotations. Explicit cell colors
 * win over table colors; table emphasis forces bold, matching rendering.
 * Cell hiding has no ordinary-cell equivalent, so revealing hidden headers
 * requires an explicit policy rather than silently losing that behavior. */
export function prepareTableCellFormats(table: Immutable<SpreadsheetTable>, cells: CellStore<AuthoredCell>,
  hiddenHeaderPolicy: "reveal" | "reject", budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}) {
  if (hiddenHeaderPolicy !== "reveal" && hiddenHeaderPolicy !== "reject") throw new TypeError("Expected an explicit hidden-header conversion policy.");
  const source = {cells, rowFormats: axes.rowFormats, columnFormats: axes.columnFormats};
  const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
  const hidden = table.hasHeaders && !style.showHeaderRow;
  if (hidden && hiddenHeaderPolicy === "reject") throw new TypeError("Converting hidden table headers requires an explicit reveal policy.");
  const effective = hidden ? {...table, style: {...style, showHeaderRow: true}} : table;
  const tables = [effective], bounds = normalizeBounds(table.range);
  if (![bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid table formatting geometry.");
  const area = (bounds.bottomRight.row - bounds.topLeft.row + 1) * (bounds.bottomRight.col - bounds.topLeft.col + 1);
  if (!Number.isSafeInteger(area)) throw new TypeError("Table formatting area is not a safe integer.");
  // Reserve the complete scan before traversal; blank cells can acquire fills.
  budget.charge("maxCellReads", area);
  const editor = new CellEditor<AuthoredCell>(source.cells, new PackedCellCodec<AuthoredCell>());
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row++) for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) {
    const derived = getSpreadsheetTableCellStyle(tables, {row, col});
    if (!derived) continue;
    const existing = editor.read(row, col);
    const original = readAuthoredFormat(source, row, col, existing);
    const {format} = resolveSpreadsheetTableCellFormat(original, derived);
    if (!format || equalData(format, original)) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(row, col, {...(existing.present ? existing.value : {content: {kind: "literal" as const, input: "", value: null}}), format});
  }
  return editor.finish();
}
