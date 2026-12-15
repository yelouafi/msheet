import {axisBaseAt, readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import {createCellTransferRecord} from "./cell-transfer-record";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { RectBounds } from "@msheet/core/bounds";
import { translateFormulaReferences } from "@msheet/formula-language";
import { CellEditor, readStoredCell, storedCellsInRange, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import { prepareRowDestinations } from "../internal/row-permutation";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Permute authored cells from an immutable source snapshot. Work scales with
 * rows and stored cells, never rectangle area; empty destinations are cleared. */
export function* planRowCellPermutation(cells: CellStore<AuthoredCell>, bounds: Immutable<RectBounds>,
  sourceRows: readonly number[], budget: CalculationBudget, axes: Omit<AuthoredFormatSource, "cells"> = {}) {
  let work = 0;
  const {topLeft, bottomRight} = bounds;
  const destinations = prepareRowDestinations(bounds, sourceRows, budget);
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  if (sourceRows.every((row, index) => row === topLeft.row + index)) return yield* editor.planFinish();
  // Both traversals read the original persistent store. Clearing sources cannot
  // change the values subsequently installed at destination coordinates.
  for (const [row, col] of storedCellsInRange<AuthoredCell>(cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    if (destinations.get(row) !== row) editor.delete(row, col);
  }
  for (const [row, col, cell] of storedCellsInRange<AuthoredCell>(cells, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    const destination = destinations.get(row)!;
    if (destination === row) continue;
    budget.charge("maxMaterializedCells", 1);
    const content = cell.content;
    const formula = content.kind === "formula" ? translateFormulaReferences(content.formula, destination - row, 0) : undefined;
    const transferredContent = content.kind === "formula" && formula !== content.formula ? {...cell, content: {kind: "formula" as const, formula: formula!}} : cell;
    const next = createCellTransferRecord({operation: "move", source: cell, destination: undefined, content: transferredContent.content,
      sourceBase: readAuthoredFormat({cells, ...axes}, row, col), destinationAxisBase: axisBaseAt({cells, ...axes}, destination, col)});
    const previous = readStoredCell<AuthoredCell>(cells, destination, col);
    editor.set(destination, col, previous.present && equalData(previous.value, next) ? previous.value : equalData(cell, next) ? cell : next);
  }
  return yield* editor.planFinish();
}

export function prepareRowCellPermutation(...args: Parameters<typeof planRowCellPermutation>) {
  const plan = planRowCellPermutation(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
