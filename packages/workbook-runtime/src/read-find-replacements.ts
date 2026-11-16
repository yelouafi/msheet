import {isPivotOwnedFindMatch} from "./read-find-match-replace-block";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { readFindCells, type WorkbookFindOptions, type WorkbookFindMatch } from "./read-find-cells";
import { replaceFindText } from "./replace-find-text";
export interface WorkbookReplacementOptions extends Omit<WorkbookFindOptions, "lookIn"> {
  readonly replacement: string;
  readonly replaceAllOccurrences?: boolean;
}
export interface WorkbookFindReplacement {readonly match: WorkbookFindMatch; readonly input: string; readonly count: number}
/** Proposed user-input replacements over one captured version; applying them is
 * a separate guarded command, never a side effect of search. */
export function readFindReplacements(state: Immutable<WorkbookState>, options: WorkbookReplacementOptions,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget): readonly WorkbookFindReplacement[] {
  if (typeof options?.replacement !== "string" || options.replaceAllOccurrences !== undefined && typeof options.replaceAllOccurrences !== "boolean")
    throw new TypeError("Invalid replacement options.");
  const matches = readFindCells(state, {...options, lookIn: "formulas", replaceableOnly: false}, registry, budget), result: WorkbookFindReplacement[] = [];
  for (const match of matches) {
    if (isPivotOwnedFindMatch(state, match, budget)) continue;
    const replacement = replaceFindText(match.text, options.query, options.replacement,
      {...options, replaceAllOccurrences: options.replaceAllOccurrences ?? true}, budget);
    if (replacement) {budget.charge("maxMaterializedCells", 1); result.push({match, input: replacement.text, count: replacement.count});}
  }
  return ownData(result);
}
