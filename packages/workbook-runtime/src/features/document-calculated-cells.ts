import {captureDocumentScalar} from "../internal/document-cell-captures";
import type {CellStoreBuilder} from "../internal/cell-store-builder";
import { readStoredCell, storedCells } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import { decodeDocumentValueFields, documentValueFromFields } from "../model/document-value";
import type { CalculatedCell } from "../model/workbook";
import { planDocumentCellRecords } from "./document-cell-records";

function decodeResult(input: unknown, builder: CellStoreBuilder<CalculatedCell>, row: number, col: number): void {
  const record = readDocumentRecord(input, ["value", "spill", "hyperlinkTarget"]), fields = decodeDocumentValueFields(record.value);
  if(record.hyperlinkTarget!==undefined&&typeof record.hyperlinkTarget!=="string")throw new TypeError("Invalid calculated hyperlink target.");
  const presentation=record.hyperlinkTarget===undefined?{}:{hyperlinkTarget:record.hyperlinkTarget as string};
  if (record.spill === undefined) {
    if(record.hyperlinkTarget===undefined)builder.addCaptured(row,col,captureDocumentScalar(fields));
    else builder.add(row,col,{value:documentValueFromFields(fields),...presentation});
    return;
  }
  const value = documentValueFromFields(fields);
  const spill = readDocumentRecord(record.spill, ["kind", "height", "width", "anchor"]);
  if (spill.kind === "anchor") {
    if (Object.hasOwn(spill, "anchor") || ![spill.height, spill.width].every(item => typeof item === "number" && Number.isSafeInteger(item) && item > 0)) {
      throw new TypeError("Invalid document spill dimensions.");
    }
    builder.add(row, col, {value, ...presentation, spill: {kind: "anchor", height: spill.height as number, width: spill.width as number}});
    return;
  }
  if (spill.kind === "child") {
    if (Object.hasOwn(spill, "height") || Object.hasOwn(spill, "width")) throw new TypeError("Invalid document spill child.");
    const anchor = readDocumentRecord(spill.anchor, ["row", "col"]);
    if (![anchor.row, anchor.col].every(item => typeof item === "number" && Number.isSafeInteger(item) && item >= 0)) {
      throw new TypeError("Invalid document spill anchor coordinate.");
    }
    builder.add(row, col, {value, ...presentation, spill: {kind: "child", anchor: {row: anchor.row as number, col: anchor.col as number}}});
    return;
  }
  throw new TypeError("Unknown document spill state.");
}

/** Validate cached result topology before restoring any workbook. Completeness
 * follows from unique coordinates plus a count per bounded anchor rectangle;
 * no dense rectangle walk is needed. Authored/formula/generated ownership must
 * additionally be validated by document assembly.
 *
 * With `topology: "claims"` only the records are decoded. Loading treats saved
 * results as a cache to compare with recalculation, and saved spill rectangles
 * as claims that the loader itself hardens (see planSavedSpillClaims): a
 * rectangle that is incomplete, overlapping or outside the worksheet is a
 * counted disagreement there, not an undecodable file. */
export function* planDocumentCalculatedCells(input: unknown, grid: {readonly rows: number; readonly cols: number},
  limits: CalculationLimits, budget: CalculationBudget, options: {readonly topology?: "validate" | "claims"} = {}) {
  const cells = yield* planDocumentCellRecords<CalculatedCell>(input, grid, {write: decodeResult}, budget);
  if (options.topology === "claims") return ownData(cells);
  const children = new Map<string, number>();
  for (const [row, col, cell] of storedCells<CalculatedCell>(cells)) {
    budget.charge("maxCellReads", 1);
    const spill = cell.spill;
    if (!spill) continue;
    if (spill.kind === "anchor") {
      if (spill.height > grid.rows - row || spill.width > grid.cols - col) throw new TypeError("Document spill exceeds its worksheet.");
      if (spill.height > limits.maxArrayCells / spill.width) throw new CalculationLimitError("maxArrayCells");
      continue;
    }
    budget.charge("maxDependencyEdges", 1);
    const {row: anchorRow, col: anchorCol} = spill.anchor;
    if (anchorRow >= grid.rows || anchorCol >= grid.cols) throw new TypeError("Document spill anchor is outside the worksheet.");
    budget.charge("maxCellReads", 1);
    const anchor = readStoredCell<CalculatedCell>(cells, anchorRow, anchorCol);
    if (!anchor.present || anchor.value.spill?.kind !== "anchor") throw new TypeError("Document spill child has no anchor.");
    const geometry = anchor.value.spill;
    if (row < anchorRow || col < anchorCol || row - anchorRow >= geometry.height || col - anchorCol >= geometry.width) {
      throw new TypeError("Document spill child lies outside its anchor rectangle.");
    }
    const key = `${anchorRow}:${anchorCol}`;
    if (!children.has(key)) budget.charge("maxMaterializedCells", 1);
    children.set(key, (children.get(key) ?? 0) + 1);
  }
  for (const [row, col, cell] of storedCells<CalculatedCell>(cells)) {
    budget.charge("maxCellReads", 1);
    const spill = cell.spill;
    if (spill?.kind === "anchor" && (children.get(`${row}:${col}`) ?? 0) !== spill.height * spill.width - 1) {
      throw new TypeError("Document spill rectangle is incomplete or overlaps another owner.");
    }
  }
  return ownData(cells);
}

export function prepareDocumentCalculatedCells(...args: Parameters<typeof planDocumentCalculatedCells>) {
  const plan = planDocumentCalculatedCells(...args);
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}
