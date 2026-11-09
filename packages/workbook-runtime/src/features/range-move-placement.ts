import {resolveWholeAxisRanges} from "./whole-axis-ranges";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import type {SingleWorkbookCommand} from "../commands";
import type {Immutable} from "../internal/owned-data";
import {ownData} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";

type Move = Extract<SingleWorkbookCommand, {kind: "range.move"}>;
type Grid = {readonly rows: number; readonly cols: number};
/** Insert first, then capture/move from the privately shifted workbook. A source
 * in the insertion lane is ambiguous and must never be captured after shifting. */
export function prepareRangeMovePlacement(command: Immutable<Move>, source: Grid, target: Grid, budget: CalculationBudget) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidRangeMove", message});
  const placement = command.targetPlacement;
  if (!placement || (placement.kind !== "overwrite" && placement.kind !== "insertCells")
    || (placement.kind === "insertCells" && placement.shift !== "down" && placement.shift !== "right"))
    return reject("Expected overwrite or insert-cells destination placement.");
  const move: Move = {kind: "range.move", sourceSheetId: command.sourceSheetId, sourceRange: command.sourceRange,
    targetSheetId: command.targetSheetId, targetStart: command.targetStart};
  if (placement.kind === "overwrite") {
    budget.charge("maxMaterializedCells", 2);
    return {status: "expanded" as const, commands: ownData([move])};
  }
  const range = command.sourceRange, start = command.targetStart;
  if (!range?.start || !range.end || range.sheet !== undefined || !start
    || ![range.start.row, range.start.col, range.end.row, range.end.col, start.row, start.col]
      .every(value => Number.isSafeInteger(value) && value >= 0)) return reject("Range move requires local integer coordinates.");
  try {
    const resolved = resolveWholeAxisRanges([range], source, budget);
    if (resolved.wholeSheet || resolved.wholeRows.length || resolved.wholeColumns.length)
      return reject("Insert Cut Cells is unavailable for whole rows, columns or sheets.");
  } catch (error) {if (error instanceof TypeError) return reject(error.message); throw error;}
  const bounds = normalizeBounds(range);
  let end;
  try {end = getCopyRangeGeometry(source, target, bounds, start).end;}
  catch (error) {if (error instanceof TypeError) return reject(error.message); throw error;}
  const down = placement.shift === "down";
  const lane = {topLeft: start, bottomRight: down ? {row: target.rows - 1, col: end.col} : {row: end.row, col: target.cols - 1}};
  if (command.sourceSheetId === command.targetSheetId && doBoundsIntersect(bounds, lane))
    return {status: "rejected" as const, code: "sourceIntersectsInsertLane", message: "The cut source intersects the destination insertion lane."};
  budget.charge("maxMaterializedCells", 3);
  return {status: "expanded" as const, commands: ownData<SingleWorkbookCommand[]>([
    {kind: "range.shiftCells", sheetId: command.targetSheetId, range: {start, end}, axis: down ? "row" : "column", operation: "insert"}, move,
  ])};
}
