import type {WorkbookDocument, WorkbookDocumentCell, WorkbookDocumentResultCell, WorkbookDocumentSheet} from "./workbook-document";
import type {WorkbookState} from "./model/workbook";
import {planWorkbookDocumentProjection} from "./export-workbook-document";
import {compareRadixKeys, planOrderedStoredCells, type CellStore} from "./internal/cell-store";
import type {Immutable} from "./internal/owned-data";

type EvaluationCell = WorkbookDocument["results"]["formulaEvaluations"][string][number];
type Coordinate = {readonly row: number; readonly col: number};
export interface WorkbookDocumentRecords extends Omit<Immutable<WorkbookDocument>, "sheets" | "results"> {
  readonly sheets: Readonly<Record<string, Omit<Immutable<WorkbookDocumentSheet>, "cells"> & {readonly cells: Iterable<WorkbookDocumentCell>}>>;
  readonly results: Omit<Immutable<WorkbookDocument["results"]>, "cells" | "formulaEvaluations"> & {
    readonly cells: Readonly<Record<string, Iterable<WorkbookDocumentResultCell>>>;
    readonly formulaEvaluations: Readonly<Record<string, Iterable<EvaluationCell>>>;
  };
}
/** Read-only serialization capability over one sealed version. Collections are
 * reusable iterables in canonical document order, not JSON arrays. Each record
 * is independently immutable; iterating retains no expanded-cell cache. */
export interface WorkbookDocumentReader {
  readonly document: WorkbookDocumentRecords;
  /** Anchor extents from the sealed calculation index; no calculated values are read. */
  readonly spillClaims: Readonly<Record<string, Iterable<{readonly row: number; readonly col: number;
    readonly data: {readonly height: number; readonly width: number}}>>>;
  readonly compareCoordinates: (left: Coordinate, right: Coordinate) => number;
}
const compareCoordinates = (left: Coordinate, right: Coordinate) => compareRadixKeys(left.row, right.row) || compareRadixKeys(left.col, right.col);

function records<T>(store: CellStore<T>): Iterable<{readonly row: number; readonly col: number; readonly data: Immutable<T>}> {
  return Object.freeze({*[Symbol.iterator]() {
    const plan = planOrderedStoredCells(store, false);
    try {
      let step = plan.next(); while (!step.done) step = plan.next();
      for (const [row, col, data] of step.value) yield Object.freeze({row, col, data});
    } finally {plan.return(undefined as never);}
  }});
}

/** Runtime-private factory. Public callers obtain readers only from complete
 * validation or an unused prepared-load capability, never from raw state. */
export function createWorkbookDocumentReader(state: Immutable<WorkbookState>): WorkbookDocumentReader {
  const plan = planWorkbookDocumentProjection<false>(state, function* <T>(store: CellStore<T>) {return records(store);});
  let step = plan.next();
  while (!step.done) step = plan.next();
  const spillClaims = Object.fromEntries(state.document.sheetOrder.map(id => [id, records(state.calculation.spillAnchors[id] ?? null)]));
  return Object.freeze({document: step.value, spillClaims: Object.freeze(spillClaims), compareCoordinates});
}
