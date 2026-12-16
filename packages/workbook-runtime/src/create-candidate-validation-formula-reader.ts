import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import {readSheetFilteredRows, readSheetFilterMode} from "./read-sheet-filtered-rows";
import { createNameFormulaReader } from "./features/name-formula-reader";
import type { AuthoredName as NamedRange } from "./model/workbook";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { getNamedRangeScope, getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import {readEnvironmentNumeric} from "./formula-environment";
import { normalizeBounds } from "@msheet/core/bounds";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";
import type { CellCoord, CellValue, SpreadsheetTable } from "@msheet/core/types";
import { getFormulaExpression, translateFormulaReferences, parse, resolveStructuredReferenceBounds, serializeDefinedName, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { tokenize } from "@msheet/formula/tokenizer";
import { evaluate, evaluateReferenceResult, evaluateFormulaRootResult } from "@msheet/formula/evaluator";
import { resolveValueConversion, coerceScalarToNumeric, isRuleFormulaResultTruthy } from "@msheet/formula/coercion";
import { type FormulaResult, createReferenceValue, createDeferredReferenceValue, type FormulaReferenceBounds, isReferenceValue, isMultiAreaReferenceValue, isArrayLikeValue, getArrayLikeTopLeftValue, markBlankTail, materializeFormulaResult } from "@msheet/formula/reference-value";
import type { EvalContext } from "@msheet/formula/eval-context";
import { readStructuralFormulaBinding, type StructuralFormulaBinding } from "./features/structural-formula-bindings";
import { lastCandidateRow, readCandidateCell } from "./features/candidate-cell";
import { resolveStoredName } from "./features/names";
import { ownData, type Immutable } from "./internal/owned-data";
import { detachData } from "./internal/detach-data";
import { createEvaluationRandom } from "./internal/evaluation-random";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";

/** Root-only formula host over one settled candidate. All contexts and domain
 * values are ephemeral; no callback can publish or edit workbook state. */
export function createCandidateValidationFormulaReader(input: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, budget: CalculationBudget) {
  const numericBackend = readEnvironmentNumeric(registry);
  const state = ownData(input), {sheets, settings, namedRanges} = state.document;
  const conversion = resolveValueConversion(settings, numericBackend);
  const ids = new Map<string, string>();
  for (const sheet of Object.values(sheets)) {budget.charge("maxMaterializedCells", 1); ids.set(sheet.name.toUpperCase(), sheet.id);}
  for (const table of Object.values(state.document.tables)) budget.charge("maxMaterializedCells", 1 + table.columns.length);
  const tables = detachData<Record<string, SpreadsheetTable>>(state.document.tables);
  const tableCount = Object.keys(tables).length;
  const nameFormulas = createNameFormulaReader(budget, registry);
  let fatal: unknown;
  function guarded<T>(read: () => T): T {
    if (fatal) throw fatal;
    try {return read();} catch (error) {fatal = error; throw error;}
  }
  const charge = (limit: "maxCellReads" | "maxExpressionSteps" | "maxFormulaEvaluations" | "maxMaterializedCells" | "maxDependencyEdges", amount = 1) =>
    guarded(() => budget.charge(limit, amount));
  function reserve(height: number, width: number) {
    return guarded(() => {
      if (![height, width].every(n => Number.isSafeInteger(n) && n >= 1) || height > limits.maxArrayCells / width)
        throw new CalculationLimitError("maxArrayCells");
      budget.charge("maxMaterializedCells", height * width);
    });
  }
  function read(sheetName: string, row: number, col: number) {
    return guarded(() => {
      charge("maxCellReads");
      const id = ids.get(sheetName.toUpperCase()), sheet = id === undefined ? undefined : sheets[id];
      if (!sheet || ![row, col].every(n => Number.isSafeInteger(n) && n >= 0) || row >= sheet.gridRows || col >= sheet.gridCols)
        return {input: "", value: new SpreadsheetError(ErrorType.REF)};
      return readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheet.id] ?? null,
        generated: state.calculation.generated[sheet.id]}, row, col, budget);
    });
  }
  // A read too large to make cell by cell (A:A) stops below its last row with content; the
  // rest is one shared blank row, charged like the cells it stands for.
  function getRangeExtent(sheet: string, top: number, left: number, bottom: number, right: number) {
    const width = right - left + 1, id = ids.get(sheet.toUpperCase());
    if (id === undefined || !(bottom - top + 1 > limits.maxArrayCells / width || bottom - top + 1 > limits.maxCellReads / width)) return bottom;
    return guarded(() => lastCandidateRow({cells: sheets[id].cells, calculated: state.calculation.cells[id] ?? null,
      generated: state.calculation.generated[id]}, top, left, bottom, right, budget));
  }
  function getRangeValues(sheet: string, top: number, left: number, bottom: number, right: number) {
    if (![top, left, bottom, right].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
      return [[new SpreadsheetError(ErrorType.REF)]];
    const last = getRangeExtent(sheet, top, left, bottom, right), width = right - left + 1;
    if (last >= top) reserve(last - top + 1, width);
    const rows: CellValue[][] = [];
    for (let row = top; row <= last; row++) {
      const values = [];
      for (let col = left; col <= right; col++) values.push(read(sheet, row, col)?.value ?? null);
      rows.push(values);
    }
    if (last < bottom) {
      charge("maxMaterializedCells", (bottom - last) * width);
      const start = rows.length;
      rows.length = bottom - top + 1;
      rows.fill(Object.freeze(Array.from({length: width}, () => null)) as CellValue[], start);
      markBlankTail(rows, start);
    }
    return rows;
  }
  function referenceFromBounds(bounds: FormulaReferenceBounds, deferred = false) {
    const read = (target: FormulaReferenceBounds) => getRangeValues(target.sheet, target.startRow, target.startCol,
      target.startRow + target.height - 1, target.startCol + target.width - 1);
    return deferred ? createDeferredReferenceValue(bounds, read) : createReferenceValue({...bounds, values: read(bounds)});
  }

  function compile(formula: string, rowOffset: number, colOffset: number) {
    charge("maxExpressionSteps", formula.length + 1);
    const translated = translateFormulaReferences(formula, rowOffset, colOffset), expression = getFormulaExpression(translated);
    if (expression === null) return undefined;
    try {return parse(tokenize(expression, {decimalSeparator: "."}), {functionRegistry: registry});} catch {return undefined;}
  }
  function run(formula: string, sheetId: string, coord: Immutable<CellCoord>, anchor: Immutable<CellCoord>, ruleId: string, referenceResult = false, definedNameKey?: string) {
      if (fatal) throw fatal;
      if (!Object.hasOwn(sheets, sheetId)) throw new TypeError("Missing validation worksheet.");
      for (const point of [coord, anchor]) if (![point.row, point.col].every(n => Number.isSafeInteger(n) && n >= 0 && n < Number.MAX_SAFE_INTEGER))
        throw new TypeError("Invalid validation formula coordinate.");
      const activeNames = new Set<string>(), expressionDepth = new WeakMap<object, number>();
      let depth = 0;
      const random = createEvaluationRandom(state.evaluation.randomSeed, ["validation", sheetId, coord.row, coord.col, ruleId, formula]);
      function expressionFor(name: Immutable<NamedRange>, caller: EvalContext) {
        const base = name.baseCell ?? name.start, current = caller.currentCell ?? base;
        const callerId = ids.get(caller.currentSheet.toUpperCase());
        if (!callerId) return undefined;
        const formula = guarded(() => nameFormulas.resolve(name, {sheetId: callerId, cell: current}));
        const parsed = formula === undefined ? null : compile(formula, 0, 0);
        const node = referenceResult && parsed?.type === "cellRef"
          ? {type: "range" as const, start: parsed.ref, end: parsed.ref, span: parsed.span} : parsed;
        const scope = getNamedRangeScope(name), id = scope.kind === "worksheet" ? scope.sheetId : ids.get(caller.currentSheet.toUpperCase());
        return node && id ? {node, id, current} : undefined;
      }
      function evaluateDefinition(defined: Immutable<NamedRange>, caller: EvalContext, referenceIntent = false): FormulaResult {
        if (defined.referenceError || !Object.hasOwn(sheets, defined.sheetId)) return new SpreadsheetError(ErrorType.REF);
        if (defined.refersTo !== undefined) {
          const key = getNamedRangeStorageKey(defined.name, getNamedRangeScope(defined));
          if (activeNames.has(key)) return new SpreadsheetError(ErrorType.CYCLE);
          const expression = expressionFor(defined, caller);
          if (!expression) return new SpreadsheetError(ErrorType.NAME);
          guarded(() => {if (++depth > limits.maxDynamicDepth) throw new CalculationLimitError("maxDynamicDepth");});
          charge("maxFormulaEvaluations"); activeNames.add(key);
          try {
            const ctx = context(expression.id, expression.current);
            const cancelAtRoot = cancelsAtFormulaRoot(expression.node);
            const result = cancelAtRoot ? evaluateFormulaRootResult(expression.node, ctx, true).value
              : referenceIntent ? evaluateReferenceResult(expression.node, ctx).value : evaluate(expression.node, ctx);
            return result === undefined ? new SpreadsheetError(ErrorType.VALUE) : result;
          }
          finally {depth--; activeNames.delete(key);}
        }
        const sheet = sheets[defined.sheetId].name, {topLeft, bottomRight} = normalizeBounds({start: defined.start, end: defined.end});
        return referenceFromBounds({sheet, startRow: topLeft.row, startCol: topLeft.col,
          height: bottomRight.row - topLeft.row + 1, width: bottomRight.col - topLeft.col + 1}, referenceIntent);
      }
      function context(id: string, cell: Immutable<CellCoord>): EvalContext {
        return {conversion, numeric: numericBackend, currentSheet: sheets[id].name, currentCell: {...cell},
          clock: state.evaluation, random, functionRegistry: registry,
          resources: {step: () => charge("maxExpressionSteps"), reserveArray: reserve},
          getCellValue: (sheet, row, col) => read(sheet, row, col)?.value ?? null,
          resolveSpillReference(sheet, row, col, referenceIntent = false) {
            const cell = read(sheet, row, col);
            if (!cell || cell.source?.kind !== "formula" || cell.spill?.kind === "child" || getFormulaExpression(cell.input) === null)
              return new SpreadsheetError(ErrorType.REF);
            const spill = cell.spill?.kind === "anchor" ? cell.spill : {height: 1, width: 1};
            return referenceFromBounds({sheet, startRow: row, startCol: col, height: spill.height, width: spill.width}, referenceIntent);
          },
          getCellInput: (sheet, row, col) => read(sheet, row, col)?.input ?? null, getRangeValues, getRangeExtent,
          isSheetFilterMode(sheet) {charge("maxCellReads"); const id = ids.get(sheet.toUpperCase()); return id !== undefined && readSheetFilterMode(state.document, id);},
          isRowFiltered(sheet, row) {charge("maxCellReads"); const id = ids.get(sheet.toUpperCase()); return id !== undefined && readSheetFilteredRows(state.document, id)?.[row] === true;},
          isRowManuallyHidden(sheet, row) {
            charge("maxCellReads"); const id = ids.get(sheet.toUpperCase());
            if (!id) return false;
            charge("maxDependencyEdges", sheets[id].rowGroups?.length ?? 0);
            return sheets[id].hiddenRows?.[row] === true || isWorksheetOutlineIndexHidden(sheets[id].rowGroups, row);
          },
          resolveStructuredReference(this: EvalContext, reference, referenceIntent = false) {
            return guarded(() => {
              charge("maxDependencyEdges", 1 + tableCount);
              const resolved = resolveStructuredReferenceBounds(reference, {tables, currentSheetId: ids.get(this.currentSheet.toUpperCase())!, currentCell: this.currentCell});
              if (resolved instanceof SpreadsheetError) return resolved;
              if (!Object.hasOwn(sheets, resolved.sheetId)) return new SpreadsheetError(ErrorType.REF);
              const {topLeft, bottomRight} = resolved.bounds, sheet = sheets[resolved.sheetId].name;
              return referenceFromBounds({sheet, startRow: topLeft.row, startCol: topLeft.col,
                height: bottomRight.row - topLeft.row + 1, width: bottomRight.col - topLeft.col + 1}, referenceIntent);
            });
          },
          resolveDefinedName(this: EvalContext, name, qualifier, referenceIntent) {
            charge("maxDependencyEdges");
            const defined = resolveStoredName(namedRanges, name, ids.get(this.currentSheet.toUpperCase())!, qualifier,
              name => ids.get(name.toUpperCase()), settings.workbookName);
            if (!defined) return undefined;
            return evaluateDefinition(defined, this, referenceIntent);
          },
          resolveDefinedNameExpression: function resolveDefinedNameExpression(this: EvalContext, name, qualifier) {
            charge("maxDependencyEdges");
            const defined = resolveStoredName(namedRanges, name, ids.get(this.currentSheet.toUpperCase())!, qualifier,
              name => ids.get(name.toUpperCase()), settings.workbookName);
            if (!defined?.refersTo || defined.referenceError) return undefined;
            let parent = Object.getPrototypeOf(this);
            while (parent && !expressionDepth.has(parent)) parent = Object.getPrototypeOf(parent);
            const currentDepth = (parent ? expressionDepth.get(parent)! : 0) + 1;
            guarded(() => {if (currentDepth > limits.maxDynamicDepth) throw new CalculationLimitError("maxDynamicDepth");});
            expressionDepth.set(this, currentDepth); charge("maxFormulaEvaluations");
            const expression = expressionFor(defined, this);
            const context = Object.create(this) as EvalContext;
            context.names = undefined;
            context.resultNames = undefined;
            context.resolveDefinedNameExpression = resolveDefinedNameExpression;
            return expression ? {node: expression.node, currentSheet: sheets[expression.id].name, currentCell: {...expression.current}, context} : undefined;
          },
        };
      }
      charge("maxFormulaEvaluations");
      const ast = compile(formula, coord.row - anchor.row, coord.col - anchor.col);
      const result = definedNameKey !== undefined
        ? evaluateDefinition(namedRanges[definedNameKey], context(sheetId, coord))
        : ast ? referenceResult ? evaluateReferenceResult(ast, context(sheetId, coord)).value
          : evaluate(ast, context(sheetId, coord)) : new SpreadsheetError(ErrorType.VALUE);
      if (fatal) throw fatal; // Domain evaluation can catch host exceptions.
      return result;
  }
  function evaluateFormula(formula: string, sheetId: string, coord: Immutable<CellCoord>, anchor: Immutable<CellCoord>, ruleId: string) {
      const result = run(formula, sheetId, coord, anchor, ruleId);
      const scalar = materializeFormulaResult(result);
      const numeric = isError(scalar) ? scalar : coerceScalarToNumeric(scalar, {conversion, clock: state.evaluation});
      // Custom rules use the first value of an array/reference. Numeric rule
      // operands still require scalar materialization; those are distinct rules.
      const custom = isArrayLikeValue(result) ? getArrayLikeTopLeftValue(result) : result;
      return ownData({custom: isError(custom) ? "error" as const : isRuleFormulaResultTruthy(custom, numericBackend),
        operand: isError(numeric) ? null : numeric.value});
  }
  function resolveListFormula(formula: string, sheetId: string, coord: Immutable<CellCoord>, ruleId: string, anchor: Immutable<CellCoord> = coord) {
    if (formula === "=#REF!" || formula.endsWith("!#REF!")) return ownData({error: "deletedRange" as const});
    const result = run(formula, sheetId, coord, anchor, ruleId, true);
    if (isError(result) && result.type === ErrorType.REF) return ownData({error: "deletedRange" as const});
    const references = isReferenceValue(result) ? [result] : isMultiAreaReferenceValue(result) ? result.areas : undefined;
    if (!references) return ownData({error: "unresolved" as const});
    charge("maxMaterializedCells", references.length);
    const areas = [];
    for (const reference of references) {
      const id = ids.get(reference.sheet.toUpperCase());
      if (!id) return ownData({error: "missingSheet" as const});
      areas.push({sheetId: id, range: {start: {row: reference.startRow, col: reference.startCol},
        end: {row: reference.startRow + reference.height - 1, col: reference.startCol + reference.width - 1}}});
    }
    return ownData({areas});
  }
  return Object.freeze({
    evaluate: evaluateFormula,
    // Exact storage identity is essential for a manager that displays local and
    // workbook names together, including names hidden by local scope.
    evaluateDefinedName(key: string, sheetId: string, coord: Immutable<CellCoord>) {
      if (!Object.hasOwn(namedRanges, key)) return undefined;
      return run("=0", sheetId, coord, coord, `defined-name:${key}`, false, key);
    },
    evaluateBinding(binding: Immutable<StructuralFormulaBinding>, sheetId: string, coord: Immutable<CellCoord>, ruleId: string) {
      const formula = guarded(() => {
        if (binding.basis.host.id !== sheetId) throw new TypeError("Validation formula binding host mismatch.");
        return readStructuralFormulaBinding(binding, coord, budget, registry);
      });
      // Resolution already instantiates at the destination. Applying the rule's
      // historical anchor again would incorrectly shift the formula twice.
      return evaluateFormula(formula, sheetId, coord, coord, ruleId);
    },
    resolveListFormula,
    resolveListName(name: string, sheetId: string, coord: Immutable<CellCoord>, ruleId: string) {
      return resolveListFormula(`=${serializeDefinedName(name.trim())}`, sheetId, coord, ruleId);
    },
  });
}
