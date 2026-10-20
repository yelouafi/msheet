import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { projectStructuralAreaReference } from "./structural-area-reference";
import { equalData } from "../internal/equal-data";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Rewrite link targets in one host's authored store. The root applies this to
 * every worksheet after relocating cells; host position does not own the target. */
export function* planStructuralHyperlinks(cells: CellStore<AuthoredCell>, targetSheetId: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  const reference = referenceAxisSplice(splice, axis);
  let work = 0;
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const [row, col, cell] of storedCells<AuthoredCell>(cells)) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    const link = cell.hyperlink;
    if (link?.kind !== "range" || link.sheetId !== targetSheetId) continue;
    let hyperlink: AuthoredCell["hyperlink"];
    if (link.areas !== undefined || generatedRegions?.length) {
      const projected = projectStructuralAreaReference({sheetId: link.sheetId, areas: link.areas ?? [link.range!]},
        targetSheetId, axis, splice, generatedRegions ?? [], budget);
      if (projected) {
        const {range: _range, areas: _areas, ...rest} = link;
        // Existing directed single ranges retain endpoint direction when the
        // transformed membership remains rectangular. Split targets are sets.
        if (projected.areas.length === 1 && link.range) {
          const area = projected.areas[0], old = link.range;
          const range = {start: {row: old.start.row <= old.end.row ? area.start.row : area.end.row,
            col: old.start.col <= old.end.col ? area.start.col : area.end.col},
            end: {row: old.start.row <= old.end.row ? area.end.row : area.start.row,
              col: old.start.col <= old.end.col ? area.end.col : area.start.col}};
          hyperlink = {...rest, range};
        } else hyperlink = {...rest, areas: projected.areas};
      }
    } else {
      const range = projectStructuralRange(link.range!, axis, reference, "reference");
      if (range) hyperlink = {...link, range};
    }
    if (equalData(hyperlink, link)) continue;
    budget.charge("maxMaterializedCells", 1);
    const next = {...cell};
    if (hyperlink) next.hyperlink = hyperlink;
    else delete next.hyperlink;
    editor.set(row, col, next);
  }
  return yield* editor.planFinish();
}

export function prepareStructuralHyperlinks(...args: Parameters<typeof planStructuralHyperlinks>) {
  const plan = planStructuralHyperlinks(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
