import {DEFAULT_COL_WIDTH} from "@msheet/core/spreadsheet-defaults";
import {getWorkbookCenterAcrossRunFacts, type WorkbookSessionSnapshot} from "@msheet/session/runtime";
import {CENTER_ACROSS_SELECTION_COLUMN_CAP, createCenterAcrossSelectionRunResolver} from "./center-across-selection";

/** Construct only for a wrapped, single-cell, effective centre-across owner.
 * Geometry is sheet pixels at scale 1; content facts remain session-owned. */
export function createCenterAcrossRunWidthReader(workbook: WorkbookSessionSnapshot["workbook"], sheetId: string,
  onReadBatch: (cellsRead: number) => void) {
  const sheet = workbook.sheet(sheetId), columnBoundaries = [0];
  for (let col = 0; col < sheet.columns; col++) columnBoundaries.push(columnBoundaries[col]!
    + (sheet.hiddenColumns[col] ? 0 : sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH));
  type Fact = ReturnType<typeof getWorkbookCenterAcrossRunFacts>[number];
  const empty = {centerAcrossSelection: false, hasContent: false, isMerged: false};
  const batches: {start: number; end: number; facts: Map<number, Fact>}[] = [];
  const owner = {centerAcrossSelection: true, hasContent: true, isMerged: false};
  let cachedRow = -1, ownerRow = -1, ownerCol = 0;
  let forwardWindow = 8, backwardWindow = 8;
  const runs = createCenterAcrossSelectionRunResolver({columnBoundaries, readCell: (row, col) => {
    // The caller already measured this eligible owner through the text model.
    if (row === ownerRow && col === ownerCol) return owner;
    let batch = batches.find(batch => col >= batch.start && col <= batch.end);
    if (!batch) {
      const backwards = col < ownerCol;
      const size = backwards ? backwardWindow : forwardWindow;
      const start = backwards ? Math.max(0, col - size + 1) : col;
      const end = backwards ? col : Math.min(sheet.columns - 1, ownerCol + CENTER_ACROSS_SELECTION_COLUMN_CAP - 1, col + size - 1);
      if (backwards) backwardWindow = Math.min(CENTER_ACROSS_SELECTION_COLUMN_CAP, size * 2);
      else forwardWindow = Math.min(CENTER_ACROSS_SELECTION_COLUMN_CAP, size * 2);
      const facts = getWorkbookCenterAcrossRunFacts(workbook, sheetId, {
        topLeft: {row, col: start}, bottomRight: {row, col: end},
      });
      batch = {start, end, facts: new Map(facts.map(fact => [fact.col, fact]))};
      batches.push(batch);
      // Charge physical positions visited, including absent/sparse facts.
      onReadBatch(end - start + 1);
    }
    return batch.facts.get(col) ?? empty;
  }});
  return (row: number, col: number): number | undefined => {
    // Only owner rows need facts. Keep windows for other owners on this row;
    // sparse titles must not materialise the intervening formatted blank rows.
    if (row !== cachedRow) {batches.length = 0; cachedRow = row;}
    ownerRow = row; ownerCol = col;
    forwardWindow = 8; backwardWindow = 8;
    runs.ensureRow(row, col, col);
    return runs.ownerRun(row, col)?.width;
  };
}
