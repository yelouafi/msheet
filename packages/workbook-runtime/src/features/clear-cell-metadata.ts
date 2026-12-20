import {RUN_CELL_FONT_KEYS, stripRunFontKeys} from "../model/rich-cell-text";
import {axisBaseAt, settleRecordFormat, type AuthoredFormatSource} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { CellCoord } from "@msheet/core/types";
import { CellEditor } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Content and table semantics have already been prepared for Clear All. */
export function prepareClearCellMetadata(source: AuthoredFormatSource, targets: readonly Immutable<CellCoord>[],
  mode: "formatting" | "all", budget: CalculationBudget) {
  const {cells} = source;
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const {row, col} of targets) {
    budget.charge("maxCellReads", 1);
    const current = editor.read(row, col);
    const format = settleRecordFormat(undefined, axisBaseAt(source, row, col));
    if (!current.present && !format) continue;
    const value = current.present ? current.value : {content: {kind: "literal" as const, input: "", value: null}};
    const {format: _format, ...unformatted} = value;
    const content = stripRunFontKeys(value.content, [...RUN_CELL_FONT_KEYS, "vertAlign"]);
    const next = {...(mode === "all" ? {content: value.content} : unformatted), content, ...(format ? {format} : {})};
    const empty = Object.keys(next).length === 1 && next.content.kind === "literal" && next.content.input === "" && next.content.value === null;
    if (current.present && equalData(next, current.value) && !(mode === "all" && empty)) continue;
    budget.charge("maxMaterializedCells", 1);
    if (empty) editor.delete(row, col);
    else editor.set(row, col, ownData(next));
  }
  const prepared = editor.finish();
  let requiredRows = 0, requiredCols = 0;
  for (const change of prepared.changes) if (change.after.present) {
    requiredRows = Math.max(requiredRows, change.row + 1); requiredCols = Math.max(requiredCols, change.col + 1);
  }
  return {...prepared, requiredRows, requiredCols};
}
