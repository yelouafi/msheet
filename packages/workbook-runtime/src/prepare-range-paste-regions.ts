import {validationFormulaBasis} from "./features/validation-formula-basis";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import {resolveCapturedRangeOrigin} from "./features/resolve-captured-range-origin";
import type {WorksheetCopyOrigins} from "./internal/worksheet-copy-origins";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {SingleWorkbookCommand} from "./commands";
import type {WorkbookState, AuthoredCell, AuthoredConditionalFormatRule, AuthoredDataValidationRule} from "./model/workbook";
import type {ValidationStep} from "./model/validation-step";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {equalData} from "./internal/equal-data";
import {unionRuleRanges} from "./internal/row-range-permutation";
import {readRangeCopySource} from "./range-copy-source";
import {planRangeCopy} from "./prepare-range-copy";
import {planTableRangeEdits} from "./prepare-table-range-edits";
import {runPivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {CellEditor, readStoredCell} from "./internal/cell-store";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";
import {projectBoundConditionalFormatRule} from "./features/project-bound-conditional-format-rule";
import {projectCopiedValidationRule} from "./features/project-copied-validation-rule";
type Rule = Immutable<AuthoredConditionalFormatRule> | Immutable<AuthoredDataValidationRule>;

/** One copied owner per original rule, even when selected areas are disjoint. */
function combineRules(rules: readonly Rule[], owners: ReadonlyMap<string, string>, budget: CalculationBudget) {
  const groups = new Map<string, Rule>();
  const result: Rule[] = [];
  for (const rule of rules) {
    budget.charge("maxMaterializedCells", 1);
    const owner = owners.get(rule.id);
    if (!owner) {result.push(rule); continue;}
    const previous = groups.get(owner);
    if (!previous) {groups.set(owner, rule); continue;}
    const definition = ({id: _id, ranges: _ranges, formulaBindings: _bindings, ...rest}: Rule) => rest;
    if (!equalData(definition(previous), definition(rule))) throw new TypeError("Copied regions disagree about a shared rule definition.");
    budget.charge("maxExpressionSteps", (previous.formulaBindings?.length ?? 0) + (rule.formulaBindings?.length ?? 0) + 1);
    const slots = new Map((previous.formulaBindings ?? []).map(slot => [slot.formula, slot]));
    for (const slot of rule.formulaBindings ?? []) {
      budget.charge("maxMaterializedCells", slot.bindings.length);
      const prior = slots.get(slot.formula);
      slots.set(slot.formula, prior ? {...prior, bindings: [...prior.bindings, ...slot.bindings]} : slot);
    }
    groups.set(owner, ownData({...previous, ranges: unionRuleRanges([...previous.ranges, ...rule.ranges], budget),
      ...(slots.size ? {formulaBindings: [...slots.values()]} : {})}));
  }
  return ownData([...result, ...groups.values()]);
}

export function* planRangePasteRegions(base: Immutable<WorkbookState>, command: Immutable<Extract<SingleWorkbookCommand, {kind: "range.pasteRegions"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget, copyOrigins?: WorksheetCopyOrigins) {
  try {
    if (!Array.isArray(command.sources) || !command.sources.length || command.sources.length > 1024) throw new TypeError("Paste requires one to 1024 source regions.");
    budget.charge("maxMaterializedCells", command.sources.length);
    const tokens = command.sources.map(source => resolveCapturedRangeOrigin(source, base.document.sheets, copyOrigins, budget));
    const sources = tokens.map(readRangeCopySource), first = sources[0].sheet;
    if (sources.some(source => source.axis)) return {status: "rejected" as const, code: "invalidRangePaste", message: "Axis captures cannot paste as regions."};
    const start = {row: Infinity, col: Infinity};
    for (let index = 0; index < sources.length; index++) {
      const source = sources[index], sheet = source.sheet;
      if (sheet.id !== first.id || sheet.name !== first.name || sheet.gridRows !== first.gridRows || sheet.gridCols !== first.gridCols)
        throw new TypeError("Paste regions require one source worksheet.");
      for (let prior = 0; prior < index; prior++) {
        budget.charge("maxExpressionSteps", 1);
        if (doBoundsIntersect(normalizeBounds(source.range), normalizeBounds(sources[prior].range))) throw new TypeError("Paste source regions overlap.");
      }
      start.row = Math.min(start.row, source.range.start.row); start.col = Math.min(start.col, source.range.start.col);
    }
    if (!command.targetStart || ![command.targetStart.row, command.targetStart.col].every(value => Number.isSafeInteger(value) && value >= 0))
      throw new TypeError("Invalid multi-region paste destination.");
    const destinationCoverage = sources.map(source => {
      budget.charge("maxMaterializedCells", 1);
      const bounds = normalizeBounds(source.range);
      const move = (coord: {row: number; col: number}) => ({
        row: command.targetStart.row + coord.row - start.row, col: command.targetStart.col + coord.col - start.col});
      return {topLeft: move(bounds.topLeft), bottomRight: move(bounds.bottomRight)};
    });
    let state = base, changed = false;
    const tableEditCoords: {readonly row: number; readonly col: number}[] = [];
    const validationSteps: Immutable<ValidationStep>[] = [], validationOwners = new Map<string, string>(), formatOwners = new Map<string, string>();
    for (let index = 0; index < sources.length; index++) {
      const source = sources[index], before = state.document.sheets[command.targetSheetId];
      const child = {kind: "range.paste" as const, source: tokens[index], targetSheetId: command.targetSheetId,
        targetStart: {row: command.targetStart.row + source.range.start.row - start.row, col: command.targetStart.col + source.range.start.col - start.col}};
      const prepared = yield* planRangeCopy(state, child, registry, limits, budget, {deferSettlement: true, destinationCoverage});
      if (prepared.status === "rejected") return prepared;
      budget.charge("maxMaterializedCells", prepared.validationSteps?.length ?? 0);
      validationSteps.push(...prepared.validationSteps ?? []);
      for (const coord of prepared.tableEditCoords ?? []) {budget.charge("maxMaterializedCells", 1); tableEditCoords.push(coord);}
      if (prepared.status !== "prepared") continue;
      state = ownData(prepared.state); changed = true;
      const after = state.document.sheets[command.targetSheetId];
      for (const [originals, earlier, current, owners] of [
        [source.sheet.dataValidationRules ?? [], before.dataValidationRules ?? [], after.dataValidationRules ?? [], validationOwners],
        [source.sheet.conditionalFormats ?? [], before.conditionalFormats ?? [], after.conditionalFormats ?? [], formatOwners],
      ] as const) {
        budget.charge("maxCellReads", earlier.length + current.length + originals.length);
        budget.charge("maxMaterializedCells", earlier.length + current.length);
        const oldIds = new Set(earlier.map(rule => rule.id)), added = current.filter(rule => !oldIds.has(rule.id));
        if (added.length !== originals.length) throw new TypeError("Copied region lost a rule owner.");
        added.forEach((rule, ordinal) => owners.set(rule.id, originals[ordinal].id));
      }
    }
    const sheet = state.document.sheets[command.targetSheetId];
    const combinedValidations = combineRules(sheet.dataValidationRules ?? [], validationOwners, budget) as readonly Immutable<AuthoredDataValidationRule>[];
    const dataValidationRules = combinedValidations.map(rule => {
      if (!validationOwners.has(rule.id)) return rule;
      const condition = rule.condition, basis = validationFormulaBasis(condition);
      if (!rule.formulaBindings?.length || !basis.anchored) return rule;
      const anchor = basis.anchor;
      const formulaAnchor = anchor && {
        row: anchor.row + command.targetStart.row - start.row,
        col: anchor.col + command.targetStart.col - start.col,
      };
      return projectCopiedValidationRule(formulaAnchor ? {...rule, condition: basis.rebuild(undefined, formulaAnchor)} : rule, budget, registry);
    });
    const combinedFormats = combineRules(sheet.conditionalFormats ?? [], formatOwners, budget) as readonly Immutable<AuthoredConditionalFormatRule>[];
    const conditionalFormats = combinedFormats.map(rule => {
      // All regions share one displacement. Keep the original definition until
      // identity validation and slot assembly finish, then project its anchor.
      const formulaAnchor = formatOwners.has(rule.id) && rule.formulaBindings?.length && rule.formulaAnchor ? {
        row: rule.formulaAnchor.row + command.targetStart.row - start.row,
        col: rule.formulaAnchor.col + command.targetStart.col - start.col,
      } : rule.formulaAnchor;
      return projectBoundConditionalFormatRule(formulaAnchor ? {...rule, formulaAnchor} : rule, budget, registry);
    });
    let candidate = base;
    if (changed) {
      const original = base.document.sheets[sheet.id], editor = new CellEditor<AuthoredCell>(original.cells, new PackedCellCodec<AuthoredCell>());
      for (const coord of tableEditCoords) {
        budget.charge("maxCellReads", 2);
        const before = editor.read(coord.row, coord.col), after = readStoredCell<AuthoredCell>(sheet.cells, coord.row, coord.col);
        if (equalData(before, after)) continue;
        budget.charge("maxMaterializedCells", 1);
        if (after.present) editor.set(coord.row, coord.col, after.value); else editor.delete(coord.row, coord.col);
      }
      const cells = editor.finish();
      // Preserve the original cell/grid baseline for dependency deltas and
      // named-range growth. All copied metadata is already installed here.
      const metadata = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
        [sheet.id]: {...sheet, cells: original.cells, gridRows: original.gridRows, gridCols: original.gridCols,
          dataValidationRules, conditionalFormats}}}});
      let authored = yield* planAuthoredCellChanges(metadata, sheet.id, {...cells,
        requiredRows: sheet.gridRows, requiredCols: sheet.gridCols}, registry, limits, budget, {placement: true});
      if (authored.status === "unchanged") authored = yield* planAuthoredCellChanges(metadata, sheet.id,
        {cells: original.cells, changes: [], requiredRows: sheet.gridRows, requiredCols: sheet.gridCols}, registry, limits, budget);
      if (authored.status === "rejected") return authored;
      if (authored.status === "prepared") candidate = ownData(authored.state);
    }
    const tables = yield* planTableRangeEdits(candidate, sheet.id, tableEditCoords, registry, limits, budget);
    return {...(tables.status !== "unchanged" ? tables : changed ? {status: "prepared" as const, state: candidate}
      : {status: "unchanged" as const}), validationSteps: ownData(validationSteps)};
  } catch (error) {
    if (error instanceof TypeError || error instanceof RangeError) return {status: "rejected" as const, code: "invalidRangePasteRegions", message: error.message};
    throw error;
  }
}

export function prepareRangePasteRegions(...args: Parameters<typeof planRangePasteRegions>) {
  return runPivotCalculationPlan(planRangePasteRegions(...args));
}
