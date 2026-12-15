import {readFindMatchReplaceBlock} from "./read-find-match-replace-block";
import { coordToLabel } from "@msheet/core/cell-address";
import { formatCellDisplayValue } from "@msheet/formula/display-format";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CellRange } from "@msheet/core/types";
import { readCandidateDomainCell } from "./features/candidate-cell";
import { storedCellsInRange, type CellStore } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { createFindTextPattern } from "./find-text-pattern";
import { readCandidateEditorInput } from "./read-candidate-editor-input";

export interface WorkbookFindOptions {
  readonly query: string;
  readonly replaceableOnly?: boolean;
  readonly sheetId?: string;
  readonly within?: "sheet" | "workbook";
  readonly lookIn?: "formulas" | "values";
  readonly searchBy?: "rows" | "columns";
  readonly matchCase?: boolean;
  readonly matchEntireCell?: boolean;
  readonly range?: Immutable<CellRange>;
}
export interface WorkbookFindMatch {
  readonly sheetId: string; readonly sheetName: string; readonly row: number; readonly col: number;
  readonly address: string; readonly label: string; readonly text: string; readonly input: string;
}

export function readFindCells(state: Immutable<WorkbookState>, options: WorkbookFindOptions,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget): readonly WorkbookFindMatch[] {
  if (!options || typeof options.query !== "string"
    || options.replaceableOnly !== undefined && typeof options.replaceableOnly !== "boolean"
    || options.within !== undefined && !["sheet", "workbook"].includes(options.within)
    || options.lookIn !== undefined && !["formulas", "values"].includes(options.lookIn)
    || options.searchBy !== undefined && !["rows", "columns"].includes(options.searchBy)
    || options.matchCase !== undefined && typeof options.matchCase !== "boolean"
    || options.matchEntireCell !== undefined && typeof options.matchEntireCell !== "boolean") throw new TypeError("Invalid find options.");
  const {document, calculation} = state, settings = document.settings;
  const sheetId = options.sheetId ?? document.sheetOrder[0];
  const sheetIds = options.within === "workbook" ? document.sheetOrder : [sheetId];
  const matches = createFindTextPattern(options.query, options.matchCase ?? false, options.matchEntireCell ?? false, budget);
  const result: WorkbookFindMatch[] = [];
  for (const id of sheetIds) {
    budget.charge("maxExpressionSteps", 1);
    if (!Object.hasOwn(document.sheets, id)) throw new RangeError("Find worksheet does not exist.");
    const sheet = document.sheets[id], range = options.within === "workbook" ? undefined : options.range;
    if (range && (range.sheet !== undefined || ![range.start, range.end].every(coord => coord
      && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col) && coord.row >= 0 && coord.col >= 0
      && coord.row < sheet.gridRows && coord.col < sheet.gridCols))) throw new RangeError("Find range must be local and inside its worksheet.");
    if (options.query === "") continue;
    const top = range ? Math.min(range.start.row, range.end.row) : 0, bottom = range ? Math.max(range.start.row, range.end.row) : sheet.gridRows - 1;
    const left = range ? Math.min(range.start.col, range.end.col) : 0, right = range ? Math.max(range.start.col, range.end.col) : sheet.gridCols - 1;
    const source = {cells: sheet.cells, calculated: calculation.cells[id] ?? null, generated: calculation.generated[id]};
    const layers: CellStore<unknown>[] = [source.cells, source.calculated, source.generated?.cells ?? null];
    const visited = new Set<string>(), found: WorkbookFindMatch[] = [];
    for (const layer of layers) for (const [row, col] of storedCellsInRange(layer, top, left, bottom, right, () => budget.charge("maxExpressionSteps", 1))) {
      budget.charge("maxExpressionSteps", 1); const key = `${row}:${col}`; if (visited.has(key)) continue;
      budget.charge("maxMaterializedCells", 1); visited.add(key);
      const cell = readCandidateDomainCell(source, row, col, budget); if (!cell) continue;
      budget.charge("maxExpressionSteps", cell.input.length + (typeof cell.value === "string" ? cell.value.length : 1));
      const text = options.lookIn === "values"
        ? formatCellDisplayValue(cell, settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage)
        : readCandidateEditorInput(state, id, row, col, registry, budget, cell);
      if (!matches(text)) continue;
      budget.charge("maxMaterializedCells", 1);
      const address = coordToLabel({row, col}), name = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`;
      found.push({sheetId: id, sheetName: sheet.name, row, col, address, label: `${name}!${address}`, text, input: cell.input});
    }
    found.sort((a, b) => {budget.charge("maxExpressionSteps", 1); return options.searchBy === "columns" ? a.col - b.col || a.row - b.row : a.row - b.row || a.col - b.col;});
    for (const match of found) {budget.charge("maxMaterializedCells", 1); result.push(match);}
  }
  return options.replaceableOnly ? classifyReplaceTargets(state, result, budget).matches : ownData(result);
}

export interface WorkbookFindReplaceTargets {
  readonly matches: readonly WorkbookFindMatch[];
  readonly protectedBlocked: boolean;
}

/** One Find scan and classification share the caller's calculation budget. */
export function readFindReplaceTargets(state: Immutable<WorkbookState>, options: WorkbookFindOptions,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget): WorkbookFindReplaceTargets {
  return classifyReplaceTargets(state, readFindCells(state, {...options, lookIn: "formulas", replaceableOnly: false}, registry, budget), budget);
}

function classifyReplaceTargets(state: Immutable<WorkbookState>, matches: readonly WorkbookFindMatch[],
  budget: CalculationBudget): WorkbookFindReplaceTargets {
  const replaceable: WorkbookFindMatch[] = [];
  let protectedBlocked = false;
  for (const match of matches) {
    const block = readFindMatchReplaceBlock(state, match, budget);
    // Hidden sheets are never Replace targets, so their locked matches do not explain an exhausted Replace.
    if (block === "protected") protectedBlocked ||= state.document.sheets[match.sheetId].visibility === "visible";
    else if (block === undefined) replaceable.push(match);
  }
  return ownData({matches: replaceable, protectedBlocked});
}
