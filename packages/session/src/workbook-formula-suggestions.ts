import {ownData} from "@msheet/core/owned-data";
import {coordToLabel} from "@msheet/core/cell-address";
import {resolveMergeAnchor} from "@msheet/core/merges";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export const WORKBOOK_FORMULA_SUGGESTION_FUNCTIONS = ["sum", "average", "count", "min", "max"] as const;
export type WorkbookFormulaSuggestionFunction = typeof WORKBOOK_FORMULA_SUGGESTION_FUNCTIONS[number];
/** Spreadsheet inference uses calculated numbers, stops at nonnumbers and prefers columns on ties. */
export function getWorkbookFormulaSuggestionsReadModel(snapshot: WorkbookSessionSnapshot) {
  const {workbook, activeSheetId} = snapshot;
  const target = resolveMergeAnchor(workbook.sheet(activeSheetId), snapshot.selection.activeCell);
  let direction: "column" | "row" | null = null, sourceRange: ReturnType<typeof workbook.adjacentNumericRanges>["column"] = null;
  let limited = false;
  if (!snapshot.editing) try {
    const runs = workbook.adjacentNumericRanges(activeSheetId, target);
    const columnLength = runs.column ? runs.column.end.row - runs.column.start.row + 1 : 0;
    const rowLength = runs.row ? runs.row.end.col - runs.row.start.col + 1 : 0;
    direction = columnLength || rowLength ? columnLength >= rowLength ? "column" : "row" : null;
    sourceRange = direction ? runs[direction] : null;
  } catch (error) {if (error instanceof CalculationLimitError) limited = true; else throw error;}
  const start = sourceRange ? coordToLabel(sourceRange.start) : "", end = sourceRange ? coordToLabel(sourceRange.end) : "";
  const reference = start === end ? start : `${start}:${end}`;
  const formulas = WORKBOOK_FORMULA_SUGGESTION_FUNCTIONS.map(functionKind => {
    try {return workbook.localizeFormula(`=${functionKind.toUpperCase()}(${reference})`);}
    catch (error) {if (error instanceof CalculationLimitError) {limited = true; return "";} throw error;}
  });
  const options = WORKBOOK_FORMULA_SUGGESTION_FUNCTIONS.map((functionKind, index) => ({function: functionKind,
    enabled: !snapshot.editing && !limited, formula: formulas[index], direction, sourceRange, target}));
  return ownData({options, primary: options[0], limited});
}
