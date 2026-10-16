import {isCellCoordinate} from "@msheet/core/cell-address";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { CellHyperlink } from "../model/cell";
import type { CellNote, CellCommentThread } from "@msheet/core/types";
import { CellEditor, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import { readDocumentRecord } from "../model/document-record";
import { decodeDocumentNote, decodeDocumentHyperlink } from "../model/document-annotations";
import { decodeDocumentCommentThread } from "../model/document-comments";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

export interface CellAnnotationWrite {
  readonly row: number;
  readonly col: number;
  readonly note?: CellNote | null;
  readonly hyperlink?: CellHyperlink | null;
  readonly commentThread?: CellCommentThread | null;
}

/** Annotation edits cannot author content, formats or calculated results.
 * Omission preserves a field; null removes it; values replace owned metadata. */
export function prepareCellAnnotations(cells: CellStore<AuthoredCell>, writes: readonly Immutable<CellAnnotationWrite>[],
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (!Array.isArray(writes)) throw new TypeError("Expected annotation writes.");
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  for (const input of writes) {
    budget.charge("maxMaterializedCells", 1);
    const value = readDocumentRecord(input, ["row", "col", "note", "hyperlink", "commentThread"]);
    if (typeof value.row !== "number" || typeof value.col !== "number"
      || !isCellCoordinate(value.row, value.col)
      || value.row >= grid.rows || value.col >= grid.cols) throw new TypeError("Annotation coordinate is outside its worksheet.");
    const previous = editor.read(value.row, value.col);
    const next = {...(previous.present ? previous.value : {content: {kind: "literal" as const, input: "", value: null}})};
    for (const field of ["note", "hyperlink", "commentThread"] as const) {
      const annotation = value[field];
      if (annotation === undefined) continue;
      if (annotation === null) delete next[field];
      else if (field === "note") next.note = decodeDocumentNote(annotation);
      else if (field === "hyperlink") next.hyperlink = decodeDocumentHyperlink(annotation, budget);
      else next.commentThread = decodeDocumentCommentThread(annotation, budget);
    }
    if (previous.present && equalData(previous.value, next)) continue;
    if (Object.keys(next).length === 1 && next.content.kind === "literal" && next.content.input === "" && next.content.value === null) {
      if (previous.present) editor.delete(value.row, value.col);
    } else editor.set(value.row, value.col, ownData(next));
  }
  return editor.finish();
}
