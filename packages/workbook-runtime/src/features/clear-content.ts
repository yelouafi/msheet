import {equalData} from "../internal/equal-data";
import {promoteAndSettle, promoteFirstRunFont} from "../model/rich-cell-text";
import {readAuthoredFormat, axisBaseAt, type AuthoredFormatSource} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { CellCoord, CellRange } from "@msheet/core/types";
import { CellEditor, readStoredCell, storedCellFieldsInRange, storedCellsInRange, type CellStore, type CellChange } from "../internal/cell-store";
import type { RectBounds } from "@msheet/core/bounds";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellInputWrite } from "./cell-input";

/** Ordinary unmerged, unprotected selections retain rectangles for validation.
 * Content edits visit only stored cells; blank selected cells still belong to
 * the retained command even though they need no input write. */
export function* planSparseClearCells(cells: CellStore<AuthoredCell>, bounds: readonly RectBounds[], budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}) {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  let changed = false;
  let work = 0;
  for (const range of bounds) for (const [row, col, read] of storedCellFieldsInRange(cells,
    range.topLeft.row, range.topLeft.col, range.bottomRight.row, range.bottomRight.col)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    if (read(["content", "kind"]) !== "formula" && read(["content", "input"]) === "" && read(["content", "value"]) === null && read(["content", "source"]) === undefined) continue;
    changed = true;
    // The editor deduplicates overlapping rectangles and retains destination
    // metadata verbatim, including number formats inferred from prior content.
    budget.charge("maxMaterializedCells", 1);
    const rich = read(["content", "runs"]) !== undefined;
    if (!rich && read.hasOnly([], ["content"])) editor.delete(row, col);
    else {
      const cell = readStoredCell(cells, row, col); if (!cell.present) throw Error("Missing clear candidate.");
      const source = {cells, ...axes};
      const base = rich ? readAuthoredFormat(source, row, col, cell) : undefined;
      const promotion = rich ? promoteAndSettle(cell.value.content, base, axisBaseAt(source, row, col)) : undefined;
      const format = promotion && !equalData(promotion.promoted, base) ? promotion.settled : cell.value.format;
      const {format: _format, ...rest} = cell.value;
      if (read.hasOnly([], ["content"]) && !format) editor.delete(row, col);
      else editor.set(row, col, {...(rich ? rest : cell.value), ...(format ? {format} : {}), content: {kind: "literal", input: "", value: null}});
    }
  }
  const next = yield* editor.planFinishCells();
  // History retains the two immutable stores. Calculation can replay actual
  // effects from those stores instead of retaining 100,000 owned presence and
  // change records solely to traverse them a few times during preparation.
  const changes: Iterable<CellChange<AuthoredCell>> = {
    *[Symbol.iterator]() {
      const seen = bounds.length > 1 ? new Set<string>() : undefined;
      for (const range of bounds) for (const [row, col, cell] of storedCellsInRange(cells,
        range.topLeft.row, range.topLeft.col, range.bottomRight.row, range.bottomRight.col)) {
        if (cell.content.kind !== "formula" && cell.content.input === "" && cell.content.value === null && cell.content.source === undefined) continue;
        if (seen) {
          const key = `${row}:${col}`;
          if (seen.has(key)) continue;
          seen.add(key);
        }
        budget.charge("maxMaterializedCells", 1);
        yield {row, col, before: {present: true, value: cell}, after: readStoredCell(next, row, col)};
      }
    },
  };
  return {cells: next, changes, changed};
}

export class SpillClearError extends TypeError {
  constructor(readonly coord: Immutable<CellCoord>, readonly anchor: Immutable<CellCoord>, readonly range: Immutable<CellRange>) {
    super("Spill result cells require their complete footprint to be cleared.");
  }
}

/** A child can only participate when the entire spill footprint is selected.
 * Only anchors become input writes; calculation removes their generated children. */
export function prepareClearContent(targets: readonly Immutable<CellCoord>[], calculated: CellStore<CalculatedCell>, budget: CalculationBudget) {
  let selected: Set<string> | undefined;
  const checked = new Set<string>(), writes: CellInputWrite[] = [];
  const key = (cell: Immutable<CellCoord>) => `${cell.row}:${cell.col}`;
  // Reserve the same selection budget before reads, but construct membership
  // only if a spill child needs its complete footprint checked.
  for (const _target of targets) budget.charge("maxMaterializedCells", 1);
  for (const target of targets) {
    budget.charge("maxCellReads", 1);
    const cell = readStoredCell(calculated, target.row, target.col);
    const spill = cell.present ? cell.value.spill : undefined;
    if (spill?.kind === "child") {
      const anchorKey = key(spill.anchor);
      if (checked.has(anchorKey)) continue;
      if (!selected) {
        selected = new Set<string>();
        for (const target of targets) selected.add(key(target));
      }
      budget.charge("maxCellReads", 1);
      const anchor = readStoredCell(calculated, spill.anchor.row, spill.anchor.col);
      const footprint = anchor.present ? anchor.value.spill : undefined;
      if (footprint?.kind !== "anchor") throw new TypeError("Spill result cells cannot be cleared independently from their anchor.");
      for (let row = spill.anchor.row; row < spill.anchor.row + footprint.height; row++)
        for (let col = spill.anchor.col; col < spill.anchor.col + footprint.width; col++) {
          budget.charge("maxCellReads", 1);
          if (!selected.has(key({row, col}))) throw new SpillClearError(target, spill.anchor, {start: spill.anchor, end: {row: spill.anchor.row + footprint.height - 1, col: spill.anchor.col + footprint.width - 1}});
        }
      budget.charge("maxMaterializedCells", 1); checked.add(anchorKey);
    } else {
      budget.charge("maxMaterializedCells", 1); writes.push({...target, input: ""});
    }
  }
  return writes;
}

/** Clearing content retains inferred number formats as well as explicit ones.
 * Ordinary empty-input parsing can remove inferred formats, so restore them
 * after input semantics have prepared the content/table changes. */
export function retainClearedCellFormats(before: CellStore<AuthoredCell>, after: CellStore<AuthoredCell>,
  writes: readonly CellInputWrite[], budget: CalculationBudget) {
  const editor = new CellEditor<AuthoredCell>(after, new PackedCellCodec<AuthoredCell>());
  for (const {row, col} of writes) {
    budget.charge("maxCellReads", 2);
    const original = readStoredCell(before, row, col);
    if (!original.present || !original.value.format) continue;
    const current = editor.read(row, col);
    if (current.present && current.value.format === original.value.format) continue;
    budget.charge("maxMaterializedCells", 1);
    editor.set(row, col, {...(current.present ? current.value : {content: {kind: "literal" as const, input: "", value: null}}), format: promoteFirstRunFont(original.value.content, original.value.format)});
  }
  return editor.finish().cells;
}
