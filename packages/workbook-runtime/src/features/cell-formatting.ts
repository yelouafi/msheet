import {RUN_CELL_FONT_KEYS, stripRunFontKeys} from "../model/rich-cell-text";
import {axisFormatsEqual} from "@msheet/core/axis-formats";
import {readAuthoredFormat, axisBaseAt, settleRecordFormat, type AuthoredFormatSource} from "./authored-format-base";
import { isCellCoordinate } from "@msheet/core/cell-address";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { CellFormat } from "@msheet/core/types";
import { mergeCellFormats } from "@msheet/core/cell-format";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

export type { EditableCellFormat, CellFormattingPatch } from "../model/authored-cell-format";
import { prepareAuthoredFormatPatch, type CellFormattingPatch } from "../model/authored-cell-format";
export interface CellFormattingWrite {readonly row: number; readonly col: number; readonly format: CellFormattingPatch}

/** Cell-only metadata preparation. Null removes a property; derived conditional
 * formatting presentations cannot be authored through this command. */
export function prepareCellFormatting(source: AuthoredFormatSource, writes: readonly CellFormattingWrite[], budget: CalculationBudget,
  post?: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats">) {
  const {cells} = source;
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  let requiredRows = 0, requiredCols = 0;
  for (const {row, col, format} of writes) {
    if (!isCellCoordinate(row, col)) throw new TypeError("Invalid cell formatting coordinate.");
    budget.charge("maxMaterializedCells", 1);
    const patch = prepareAuthoredFormatPatch(format);
    const previous = editor.read(row, col);
    const content = previous.present ? stripRunFontKeys(previous.value.content, RUN_CELL_FONT_KEYS.filter(key => Object.hasOwn(patch, key))) : undefined;
    const runsChanged = previous.present && content !== previous.value.content;
    const base = readAuthoredFormat(source, row, col, previous);
    const mergedFormat = mergeCellFormats(base, patch as Partial<CellFormat>);
    const postBase = axisBaseAt({cells, ...(post ?? source)}, row, col);
    const inherits = (!previous.present || previous.value.format === undefined) && axisFormatsEqual(mergedFormat ?? {}, postBase ?? {});
    if (!runsChanged && inherits) continue;
    const merged = inherits ? undefined : settleRecordFormat(mergedFormat, postBase);
    if (!runsChanged && !previous.present && !merged) continue;
    const next = {...(previous.present ? previous.value : {content: {kind: "literal" as const, input: "", value: null}})};
    if (content) next.content = content;
    if (merged) next.format = merged; else delete next.format;
    if (!merged && next.content.kind === "literal" && next.content.input === "" && next.content.value === null && Object.keys(next).length === 1) {
      editor.delete(row, col); continue;
    }
    const original = readStoredCell(cells, row, col), owned = ownData(next);
    editor.set(row, col, original.present && equalData(original.value, owned) ? original.value : owned);
  }
  const prepared = editor.finish();
  for (const change of prepared.changes) if (change.after.present) {
    requiredRows = Math.max(requiredRows, change.row + 1); requiredCols = Math.max(requiredCols, change.col + 1);
  }
  return {...prepared, requiredRows, requiredCols};
}
