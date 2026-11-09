import {axisBaseAt, readAuthoredFormat, type AuthoredFormatSource} from "./authored-format-base";
import {planBlankTransferFormats} from "./blank-transfer-formats";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {ReferenceMoveCellFields} from "./reference-move-contract";
import {isCoordInBounds, type RectBounds} from "@msheet/core/bounds";
import type {CellCoord} from "@msheet/core/types";
import {CellEditor, readStoredCell, storedCells, storedCellsInRange, type CellStore} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {AuthoredCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {createCellTransferRecord, createFormatOnlyTransferRecord, settleCellTransferFormat, type CellTransferDestination} from "./cell-transfer-record";
import {moveCellContent} from "./move-cell-content";
import {moveCellHyperlink} from "./move-cell-hyperlink";
import {rewriteMovedFormulaNames, type MoveFormulaNameScope} from "./move-formula-name-scope";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";

interface MoveSheetCells extends CellTransferDestination {
  readonly id: string;
  readonly name: string;
  readonly rows: number;
  readonly cols: number;
  readonly cells: CellStore<AuthoredCell>;
}

/** Detached authored-cell changes for a contiguous move. All reads use the
 * original stores, including formulas elsewhere in the workbook. The command
 * root still owns protection, generated regions, bindings, metadata and commit. */
export function* planMoveRangeCells(sheets: readonly MoveSheetCells[], sourceSheetId: string, targetSheetId: string,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget,
  nameScope: MoveFormulaNameScope, registry: FormulaFunctionRegistryReadView, formulaBounds?: Immutable<RectBounds>, formats?: {
    readonly sourceFormatView: AuthoredFormatSource; readonly destinationFormatView: CellTransferDestination;
    readonly blankBounds?: Immutable<RectBounds>; readonly blankTarget?: Immutable<RectBounds>;
  }) {
  if (nameScope.sourceSheetId !== sourceSheetId || nameScope.targetSheetId !== targetSheetId)
    throw new TypeError("Cell move name scope does not match the source and destination.");
  let work = 0;
  const byId = new Map<string, MoveSheetCells>();
  for (const sheet of sheets) {
    if (++work % 128 === 0) yield;
    budget.charge("maxCellReads", 1);
    if (byId.has(sheet.id)) throw new TypeError("Cell move requires unique worksheet identities.");
    byId.set(sheet.id, sheet);
  }
  const source = byId.get(sourceSheetId), target = byId.get(targetSheetId);
  if (!source || !target) throw new TypeError("Cell move requires existing source and destination worksheets.");
  if (source.name !== nameScope.sourceSheetName || target.name !== nameScope.targetSheetName)
    throw new TypeError("Cell move name scope has stale worksheet names.");
  const {from, through, end} = getCopyRangeGeometry(source, target, bounds, start);
  if (source === target && from.row === start.row && from.col === start.col) return [];
  const targetBounds = {topLeft: start, bottomRight: end};
  const sourceFormatView = formats?.sourceFormatView ?? source, destinationFormatView = formats?.destinationFormatView ?? target;
  const editors = new Map<string, CellEditor<AuthoredCell>>();
  const editorFor = (sheet: MoveSheetCells) => {
    let editor = editors.get(sheet.id);
    if (!editor) {editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>()); editors.set(sheet.id, editor);}
    return editor;
  };
  const visit = () => budget.charge("maxCellReads", 1);
  // Clear before installing any moved data. In overlapping moves this removes
  // vacated source cells but never erases newly installed destination cells.
  for (const [sheet, range] of [[source, bounds], [target, targetBounds]] as const)
    for (const [row, col, cell] of storedCellsInRange(sheet.cells, range.topLeft.row, range.topLeft.col,
      range.bottomRight.row, range.bottomRight.col, visit)) {
      if (++work % 128 === 0) yield;
      budget.charge("maxMaterializedCells", 1);
      // Vacating protected source cells must retain their editability. The same
      // settlement owner preserves all R1 fields when formatting is forbidden.
      const format = sheet === source && source.protection ? settleCellTransferFormat({
        destinationBase: readAuthoredFormat(source, row, col, {present: true, value: cell}),
        destinationAxisBase: axisBaseAt(source, row, col), destinationProtection: source.protection,
      }) : undefined;
      if (format === undefined) editorFor(sheet).delete(row, col);
      else editorFor(sheet).set(row, col, createFormatOnlyTransferRecord(format));
    }
  for (const sheet of sheets) for (const [row, col, cell] of storedCells(sheet.cells)) {
    if (++work % 128 === 0) yield;
    visit();
    const moves = sheet.id === source.id && isCoordInBounds(bounds, {row, col});
    if (!moves && sheet.id === target.id && isCoordInBounds(targetBounds, {row, col})) continue;
    if (!moves && cell.content.kind !== "formula" && cell.hyperlink?.kind !== "range") continue;
    const destination = moves ? target : sheet;
    const at = moves ? {row: start.row + row - from.row, col: start.col + col - from.col} : {row, col};
    let content = moveCellContent(cell.content, {sourceSheetName: source.name, targetSheetName: target.name,
      sourceStart: formulaBounds?.topLeft ?? from, sourceEnd: formulaBounds?.bottomRight ?? through, targetStart: start,
      referenceHostSheetName: sheet.name, outputHostSheetName: destination.name}, budget);
    if (moves && content.kind === "formula" && source.id !== target.id)
      content = {kind: "formula", formula: rewriteMovedFormulaNames(content.formula, nameScope, budget, registry)};
    const previous = readStoredCell(destination.cells, at.row, at.col);
    const link = moveCellHyperlink(cell.hyperlink, {sourceSheetId, targetSheetId, targetSheetName: target.name, bounds: formulaBounds ?? bounds, start}, budget);
    const references = {content, hyperlink: link} satisfies ReferenceMoveCellFields;
    const next = createCellTransferRecord({operation: "move", source: link === cell.hyperlink ? cell : {...cell, hyperlink: references.hyperlink},
      destination: previous.present ? previous.value : undefined, content: references.content,
      sourceBase: readAuthoredFormat(moves ? sourceFormatView : sheet, row, col), destinationAxisBase: axisBaseAt(moves ? destinationFormatView : destination, at.row, at.col),
      destinationBase: readAuthoredFormat(moves ? destinationFormatView : destination, at.row, at.col, previous), destinationProtection: moves ? destination.protection : undefined});
    if (!moves && equalData(cell, next)) continue;
    budget.charge("maxMaterializedCells", 1);
    editorFor(destination).set(at.row, at.col, previous.present && equalData(previous.value, next) ? previous.value : next);
  }
  for (const cell of planBlankTransferFormats(sourceFormatView, destinationFormatView, formats?.blankBounds ?? bounds, formats?.blankTarget ?? targetBounds, budget)) {
    if (++work % 128 === 0) yield;
    if (cell.format !== undefined) editorFor(target).set(cell.row, cell.col, createFormatOnlyTransferRecord(cell.format));
  }
  const results = [];
  for (const [sheetId, editor] of editors) {
    const result = yield* editor.planFinish();
    if (result.changes.length) results.push({sheetId, ...result});
  }
  return results;
}

export function moveRangeCells(...args: Parameters<typeof planMoveRangeCells>) {
  const plan = planMoveRangeCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
