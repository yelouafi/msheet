import type {BorderEdge, CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {copyRangeBorders, prepareCopyRangeBorders} from "./copy-range-borders";

type SheetEdges = {readonly id: string; readonly edges: Readonly<Record<string, Immutable<BorderEdge>>>;
  readonly rows: number; readonly cols: number};

/** Detached border contribution transfer. Source clearing happens before target
 * placement; both operations read captured source contributions. Outside owners
 * at shared edges survive, and placed contributions receive fresh precedence. */
export function moveRangeBorders(source: SheetEdges, destination: SheetEdges, bounds: Immutable<RectBounds>,
  start: Readonly<CellCoord>, nextOrder: number, budget: CalculationBudget) {
  getCopyRangeGeometry(source, destination, bounds, start);
  if (!Number.isSafeInteger(nextOrder) || nextOrder < 0) throw new TypeError("Invalid border move order cursor.");
  const sameSheet = source.id === destination.id;
  if (sameSheet && (source.edges !== destination.edges || source.rows > destination.rows || source.cols > destination.cols))
    throw new TypeError("A same-sheet border move requires one captured source version.");
  if (sameSheet && bounds.topLeft.row === start.row && bounds.topLeft.col === start.col)
    return {sourceEdges: source.edges, targetEdges: destination.edges, nextOrder};
  const cleared = copyRangeBorders({...source, edges: {}}, source, bounds, bounds.topLeft, budget);
  const placed = prepareCopyRangeBorders(source, sameSheet ? {...destination, edges: cleared} : destination,
    bounds, start, nextOrder, budget);
  return {sourceEdges: sameSheet ? placed.edges : cleared, targetEdges: placed.edges, nextOrder: placed.nextOrder};
}
