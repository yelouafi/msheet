import {PackedCellCodec} from "./internal/packed-cell-codec";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {getNamedRangeScope, getNamedRangeStorageKey, isValidNamedRangeName, normalizeNamedRangeKey} from "@msheet/core/named-ranges";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {NamedRangeScope} from "@msheet/core/types";
import type {SingleWorkbookCommand} from "./commands";
import {NameReferenceCaptureError, decodeNameReferenceRename, renamedReferenceMatches, rewriteRenamedNameReferences} from "./features/name-reference-rename";
import {prepareFormulaRewrite} from "./features/sheet-references";
import {createRuleFormulaSlots} from "./features/create-rule-formula-slots";
import {validationListFormula} from "./features/validation-list-formula";
import {readStructuralFormulaBinding} from "./features/structural-formula-bindings";
import {readPivotThresholdFormulaProgram} from "./features/pivot-formula-program";
import {resolveStoredName} from "./features/names";
import {CellEditor, readStoredCell, storedCells, type CellChange} from "./internal/cell-store";
import {ownData, type Immutable} from "./internal/owned-data";
import type {Preparation} from "./internal/command-coordinator";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import type {AuthoredCell, AuthoredName, WorkbookState} from "./model/workbook";
import {planCalculatedState} from "./prepare-calculated-state";

/** Rename and dependent references are one private candidate and history step. */
export function *planNameRename(state: Immutable<WorkbookState>, command: Immutable<Extract<SingleWorkbookCommand, {kind: "name.rename"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  const {document} = state;
  if (typeof command.name !== "string" || typeof command.newName !== "string"
    || !isValidNamedRangeName(command.name) || !isValidNamedRangeName(command.newName)) return reject("invalidName", "Invalid defined name.");
  const scope = command.scope ?? {kind: "workbook"};
  if (scope.kind !== "workbook" && (scope.kind !== "worksheet" || !Object.hasOwn(document.sheets, scope.sheetId)))
    return reject("invalidName", "Invalid name scope.");
  const oldKey = getNamedRangeStorageKey(command.name, scope), newName = command.newName.trim(), newKey = getNamedRangeStorageKey(newName, scope);
  const current = Object.hasOwn(document.namedRanges, oldKey) ? document.namedRanges[oldKey] : undefined;
  if (!current) return reject("missingName", "The defined name does not exist.");
  if (current.source) return reject("generatedName", "The defined name is managed by a PivotTable.");
  if (oldKey !== newKey && Object.hasOwn(document.namedRanges, newKey)) return reject("duplicateName", "The defined name already exists.");
  if (Object.values(document.tables).some(table => normalizeNamedRangeKey(table.name) === normalizeNamedRangeKey(newName)))
    return reject("tableNameConflict", "The name conflicts with a table.");
  if (current.name === newName) return {status: "unchanged"};
  try {
    const transform = decodeNameReferenceRename({kind: "renameName", oldName: current.name, newName, scope,
      workbookName: document.settings.workbookName,
      destination: {hasWorkbookName: Object.hasOwn(document.namedRanges, getNamedRangeStorageKey(newName)),
        localSheetIds: Object.values(document.sheets).filter(sheet => Object.hasOwn(document.namedRanges,
          getNamedRangeStorageKey(newName, {kind: "worksheet", sheetId: sheet.id}))).map(sheet => sheet.id)}, sheets: Object.values(document.sheets).map(sheet => ({id: sheet.id, name: sheet.name,
        hasLocalName: Object.hasOwn(document.namedRanges, getNamedRangeStorageKey(current.name, {kind: "worksheet", sheetId: sheet.id}))}))}, budget);
    const names: Record<string, Immutable<AuthoredName>> = {...document.namedRanges};
    for (const [key, name] of Object.entries(names)) {
      budget.charge("maxMaterializedCells", 1);
      if (name.refersTo === undefined || name.referenceError || name.formulaBindings) continue;
      const local = getNamedRangeScope(name), localSheet = local.kind === "worksheet" ? document.sheets[local.sheetId] : undefined;
      const template = rewriteRenamedNameReferences(name.refersTo, localSheet?.id, transform, budget, registry);
      const differs = Object.values(document.sheets).some(caller => rewriteRenamedNameReferences(name.refersTo!, localSheet?.id ?? caller.id, transform, budget, registry) !== template);
      if (!differs) continue;
      const formulaBindings = Object.values(document.sheets).map(caller => {
        budget.charge("maxMaterializedCells", 1);
        const host = {id: caller.id, name: caller.name}, referenceHost = localSheet ? {id: localSheet.id, name: localSheet.name} : host;
        return {callerSheetId: caller.id, bindings: [{range: {start: {row: 0, col: 0}, end: {row: caller.gridRows - 1, col: caller.gridCols - 1}},
          basis: {formula: name.refersTo!, anchor: name.baseCell ?? name.start, host, referenceHost, target: referenceHost}, transforms: []}]};
      });
      names[key] = ownData({...name, formulaBindings});
    }
    const matches = (name: string, sheetId: string) => normalizeNamedRangeKey(name) === normalizeNamedRangeKey(current.name)
      && renamedReferenceMatches(transform, sheetId, undefined, budget);
    const metadataNeedsScope = (name: string, sheetId: string) => oldKey !== newKey && (
      matches(name, sheetId) && scope.kind === "workbook" && transform.destination!.localSheetIds.includes(sheetId)
      || scope.kind === "worksheet" && scope.sheetId === sheetId && transform.destination!.hasWorkbookName
        && normalizeNamedRangeKey(name) === normalizeNamedRangeKey(newName));
    const preparedSheets = Object.fromEntries(Object.entries(document.sheets).map(([id, sheet]) => {
      const dataValidationRules = sheet.dataValidationRules?.map(rule => {
        budget.charge("maxMaterializedCells", 1);
        const condition = rule.condition;
        if (rule.formulaBindings || condition.kind !== "list" || condition.source.kind !== "namedRange"
          || !metadataNeedsScope(condition.source.name, id)) return rule;
        const formula = validationListFormula(condition);
        if (!formula) return rule;
        // Keep the source label as the slot identity. The retained program below
        // gains qualification without changing the list's original name target.
        return {...rule, formulaBindings: createRuleFormulaSlots([formula], rule.ranges, rule.ranges[0].start, sheet, budget)};
      });
      return [id, dataValidationRules ? {...sheet, dataValidationRules} : sheet];
    }));
    const rewritten = prepareFormulaRewrite({sheets: preparedSheets, names, tables: document.tables,
      programs: state.calculation.programs, budget, bindingTransform: transform,
      rewrite: (formula, owner) => rewriteRenamedNameReferences(formula, owner.sheetId, transform, budget, registry)});
    const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {...rewritten.changes};
    const sheets = {...rewritten.sheets};
    const namedRanges = {...rewritten.names};
    const renamed = {...namedRanges[oldKey], name: newName};
    delete namedRanges[oldKey]; namedRanges[newKey] = renamed;
    const rewriteNamedMetadata = <T extends {readonly name: string; readonly scope?: Immutable<NamedRangeScope>}>(source: T, sheetId: string): T => {
      const target = resolveStoredName(document.namedRanges, source.name, sheetId, undefined, () => undefined, null, source.scope);
      if (!target) return source;
      const targetScope = getNamedRangeScope(target), targetKey = getNamedRangeStorageKey(target.name, targetScope);
      const name = targetKey === oldKey ? newName : source.name;
      const nextTarget = resolveStoredName(namedRanges, name, sheetId, undefined, () => undefined, null, source.scope);
      const expectedKey = targetKey === oldKey ? newKey : targetKey;
      const needsScope = !nextTarget || getNamedRangeStorageKey(nextTarget.name, getNamedRangeScope(nextTarget)) !== expectedKey;
      return name !== source.name || needsScope ? {...source, name, ...(needsScope ? {scope: targetScope} : {})} : source;
    };
    const renameMetadataReference = (name: string, sheetId: string) => {
      const matched = matches(name, sheetId);
      if (metadataNeedsScope(name, sheetId))
        throw new NameReferenceCaptureError("This metadata reference requires an explicit name scope to preserve its target.");
      return matched ? newName : name;
    };
    for (const [sheetId, sheet] of Object.entries(sheets)) {
      // Conditional formats are evaluated on demand, so ordinary calculation
      // does not necessarily visit their retained programs before publication.
      for (const rule of sheet.conditionalFormats ?? []) {
        budget.charge("maxMaterializedCells", 1);
        for (const slot of rule.pivotFormulas?.slots ?? [])
          readPivotThresholdFormulaProgram(slot.program, budget, registry);
        for (const slot of rule.formulaBindings ?? []) for (const binding of slot.bindings)
          readStructuralFormulaBinding(binding, binding.range.start, budget, registry);
      }
      const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
      for (const [row, col, cell] of storedCells<AuthoredCell>(sheet.cells)) {
        budget.charge("maxCellReads", 1);
        if (cell.hyperlink?.kind === "namedRange") {
          const hyperlink = rewriteNamedMetadata(cell.hyperlink, sheetId);
          if (hyperlink !== cell.hyperlink) editor.set(row, col, {...cell, hyperlink});
        }
      }
      const edited = editor.finish();
      const dataValidationRules = sheet.dataValidationRules?.map(rule => {
        budget.charge("maxMaterializedCells", 1);
        const condition = rule.condition;
        // Empty coverage cells need not be evaluated during calculation. Replay
        // each uniform binding now so an unusable qualifier cannot be committed
        // as a latent failure that appears only when the user enters a value.
        if (rule.formulaBindings) {
          for (const slot of rule.formulaBindings) for (const binding of slot.bindings)
            readStructuralFormulaBinding(binding, binding.range.start, budget, registry);
          return rule;
        }
        if (condition.kind !== "list" || condition.source.kind !== "namedRange") return rule;
        const name = renameMetadataReference(condition.source.name, sheetId);
        return name !== condition.source.name ? {...rule, condition: {...condition, source: {...condition.source, name}}} : rule;
      });
      if (edited.changes.length) {
        // Rebuild receipts against the original authored store when the same
        // cell had both a formula and a hyperlink rewritten.
        const combined = new CellEditor<AuthoredCell>(document.sheets[sheetId].cells, new PackedCellCodec<AuthoredCell>());
        for (const change of [...(rewritten.changes[sheetId] ?? []), ...edited.changes]) {
          const cell = readStoredCell<AuthoredCell>(edited.cells, change.row, change.col);
          if (cell.present) combined.set(change.row, change.col, cell.value);
        }
        changes[sheetId] = combined.finish().changes;
      }
      sheets[sheetId] = {...sheet, cells: edited.cells, ...(dataValidationRules ? {dataValidationRules} : {})};
    }
    const sheetObjects = Object.fromEntries(Object.entries(document.sheetObjects).map(([id, object]) => {
      budget.charge("maxMaterializedCells", 1);
      if (object.kind !== "chart") return [id, object];
      const source = object.chart?.source;
      if (source?.kind !== "namedRange") return [id, object];
      const nextSource = rewriteNamedMetadata(source, object.sheetId);
      return [id, nextSource !== source ? {...object, chart: {...object.chart, source: nextSource}} : object];
    }));
    return (yield* planCalculatedState(ownData({...state, document: {...document, namedRanges, sheets,
      tables: rewritten.tables, sheetObjects}}), changes, registry, limits, now, budget));
  } catch (error) {
    if (error instanceof NameReferenceCaptureError) return reject("nameCaptureConflict", error.message);
    if (error instanceof CalculationLimitError) return reject("calculationLimit", error.message);
    throw error;
  }
}

export function prepareNameRename(...args: Parameters<typeof planNameRename>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planNameRename(...args));
}
