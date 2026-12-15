import {normalizeBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {SingleWorkbookCommand} from "../commands";
import type {Immutable} from "../internal/owned-data";
import {ownData} from "../internal/owned-data";
import {CellShift} from "../internal/cell-shift";
import {readDocumentRecord} from "../model/document-record";
import type {CalculationBudget} from "../model/calculation-limits";
import {readRangeCopySource} from "../range-copy-source";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {shiftCapturedRangeSource} from "./shift-captured-range-source";
type Paste = Extract<SingleWorkbookCommand, {kind: "range.paste"}>;

export function prepareRangePastePlacement(command: Immutable<Paste>,
  target: {readonly id: string; readonly name: string; readonly rows: number; readonly cols: number},
  budget: CalculationBudget, registry: FormulaFunctionRegistryReadView) {
  const placement = readDocumentRecord(command.targetPlacement, ["kind", "shift"]);
  if (placement.kind !== "overwrite" && placement.kind !== "insertCells"
    || placement.kind === "overwrite" && placement.shift !== undefined
    || placement.kind === "insertCells" && placement.shift !== "down" && placement.shift !== "right")
    throw new TypeError("Expected overwrite or insert-cells destination placement.");
  const paste: Paste = {kind: "range.paste", source: command.source, targetSheetId: command.targetSheetId, targetStart: command.targetStart};
  budget.charge("maxMaterializedCells", 3);
  if (placement.kind === "overwrite") return ownData<SingleWorkbookCommand[]>([paste]);
  const capture = readRangeCopySource(command.source), start = command.targetStart;
  if (capture.axis) throw new TypeError("Axis captures cannot insert cells.");
  if (!start || ![start.row, start.col].every(value => Number.isSafeInteger(value) && value >= 0))
    throw new TypeError("Range paste requires local integer coordinates.");
  const {end} = getCopyRangeGeometry({rows: capture.sheet.gridRows, cols: capture.sheet.gridCols}, target, normalizeBounds(capture.range), start);
  const down = placement.shift === "down", axis = down ? "row" : "col", other = down ? "col" : "row";
  const shift = new CellShift("insert", axis, down ? target.rows : target.cols, start[axis], end[axis] - start[axis] + 1, start[other], end[other]);
  const source = shiftCapturedRangeSource(command.source, target, shift, budget, registry);
  return ownData<SingleWorkbookCommand[]>([
    {kind: "range.shiftCells", sheetId: target.id, range: {start, end}, axis: down ? "row" : "column", operation: "insert"},
    {...paste, source},
  ]);
}
