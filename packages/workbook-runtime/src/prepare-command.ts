import { prepareSheetMove } from "./features/sheets";
import type { WorkbookStructuralChange } from "./model/structural-change";
import { prepareStructuralCandidate } from "./prepare-structural-candidate";
import { prepareNameSheetCreation } from "./features/name-sheet-creation";
import { prepareNameGridGrowth } from "./features/name-grid-growth";
import { prepareTrimWhitespace } from "./features/trim-whitespace";
import { prepareClearRangeMetadata } from "./prepare-clear-range-metadata";
import { prepareRangeTargets } from "./features/range-targets";
import { prepareClearContent, retainClearedCellFormats } from "./features/clear-content";
import { prepareSlicerPresentation } from "./prepare-slicer-presentation";
import { prepareSheetCopy } from "./prepare-sheet-copy";
import { prepareRangeFormatting } from "./features/range-formatting";
import { prepareBorderPreset } from "./features/border-preset";
import { prepareSlicerConnections } from "./prepare-slicer-connections";
import { prepareSlicerSelectionCommand } from "./prepare-slicer-selection";
import { prepareSlicerCreation } from "./prepare-slicer-creation";
import { prepareSlicerDeletion } from "./prepare-slicer-deletion";
import { prepareVisualObjectEdit } from "./prepare-visual-object-edit";
import type { ValidationStep, ValidationRowPermutation } from "./model/validation-step";
import { prepareWorkbookCandidate } from "./prepare-workbook-candidate";
import { prepareOutlineEdit } from "./prepare-outline-edit";
import { prepareCellAnnotations } from "./features/cell-annotations";
import { prepareCellMerges } from "./features/cell-merges";
import { prepareSheetProtection } from "./features/sheet-protection";
import { decodeDocumentPrintSettings } from "./features/document-print-settings";
import { checkCellCommandProtection } from "./features/cell-command-protection";
import { checkFilterProtection } from "./features/filter-protection";
import { checkDefinitionCommandProtection } from "./features/definition-command-protection";
import { checkPivotCommandProtection } from "./features/pivot-command-protection";
import { validateCommandWrites } from "./validate-command-writes";
import type { ValidationFeedback } from "./validation-issue";
import { prepareDataValidationEdit } from "./prepare-data-validation-edit";
import { preparePivotFormatScopes } from "./prepare-pivot-format-scopes";
import { prepareConditionalFormatEdit } from "./prepare-conditional-format-edit";
import { prepareConditionalFormatRemoval } from "./features/conditional-format-removal";
import { prepareConditionalFormatClear } from "./features/conditional-format-clear";
import { prepareConditionalFormatOrder } from "./features/conditional-format-order";
import { prepareTableColumnResizeCommand } from "./prepare-table-column-resize";
import { prepareTableStyle } from "./features/table-style";
import { renameNamedRangeQualifierRefsInFormula, renameTableRefsInFormula, renameTableColumnsRefsInFormula, invalidateTableColumnRefsInFormula } from "@msheet/formula-language";
import { prepareTableRemoval } from "./features/table-removal";
import { prepareTableRowResizeCommand } from "./prepare-table-row-resize";
import { prepareTableColumnTotal, prepareTableTotalCells } from "./features/table-totals";
import { prepareTableTotalOverrides } from "./features/table-total-overrides";
import { prepareTableTotalGeometry } from "./features/table-total-geometry";
import { prepareTableColumnFormula, prepareTableFormulaOverrides } from "./features/table-column-formula";
import { prepareSort } from "./prepare-sort";
import { prepareFilterDefinition } from "./features/filter-definition";
import { prepareAxisVisibility } from "./features/axis-visibility";
import { prepareSheetObjectRemoval } from "./features/sheet-object-removal";
import { prepareTableHeaders, writeTableHeaderCells } from "./features/table-headers";
import { equalData } from "./internal/equal-data";
import { prepareTableName } from "./features/table-name";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import { prepareName } from "./features/names";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { prepareTableCreation } from "./features/table-creation";
import { prepareFormulaRewrite, prepareSheetReferenceRename } from "./features/sheet-references";
import { CalculationLimitError, createCalculationBudget, DEFAULT_CALCULATION_LIMITS, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type { WorkbookCommand } from "./commands";
import type { AuthoredCell, CalculatedCell, CalculatedPivot, WorkbookState } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import type { Version } from "./internal/version-store";
import type { Preparation } from "./internal/command-coordinator";
import { prepareCustomColor, prepareSettings } from "./features/settings";
import { prepareSheetCreation, prepareSheetOrder, prepareSheetPresentation } from "./features/sheets";
import { prepareSheetDimensions } from "./features/sheet-dimensions";
import { prepareCellBorders } from "./features/cell-borders";
import { prepareCellFormatting } from "./features/cell-formatting";
import { prepareCellInputs } from "./features/cell-input";
import { preparePivotName } from "./features/pivot-name";
import { preparePivotSourceEdit } from "./prepare-pivot-source-edit";
import { preparePivotMovement } from "./prepare-pivot-movement";
import { preparePivotDeletion } from "./prepare-pivot-deletion";
import { preparePivotDefinitionEdit } from "./prepare-pivot-definition-edit";
import { preparePivotCreation } from "./prepare-pivot-creation";
import { prepareSheetDeletion } from "./prepare-sheet-deletion";
import { prepareSettledPivotRefresh } from "./prepare-settled-pivot-refresh";
import { prepareCalculatedState } from "./prepare-calculated-state";
import { CellEditor, readStoredCell } from "./internal/cell-store";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";

type OperationPreparation = Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]; readonly rowPermutation?: Immutable<ValidationRowPermutation>;
  readonly retainedPivots?: Readonly<Record<string, Immutable<CalculatedPivot>>>};

/** Explicit workbook orchestration. It grants features only their own inputs;
 * no feature can call back into this dispatcher or publish intermediate work. */
export function prepareWorkbookCommand(base: Version<WorkbookState>, command: Immutable<WorkbookCommand>, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits = DEFAULT_CALCULATION_LIMITS, now: Date = new Date(), budget: CalculationBudget = createCalculationBudget(limits)): Preparation<WorkbookState, ValidationFeedback, readonly WorkbookStructuralChange[]> {
  const time = now.getTime();
  if (!Number.isFinite(time)) throw new TypeError("Invalid workbook evaluation time.");
  now = new Date(time);
  const evaluation = {time, randomSeed: Math.floor(Math.random() * 4294967296)};
  const captured = ownData({...base.state, evaluation});
  const prepared = prepareCommand({...base, state: captured}, command, registry, limits, new Date(time), budget, base.state);
  if (prepared.status === "rejected") return {status: prepared.status, code: prepared.code, message: prepared.message};
  const settled = prepared.status === "prepared"
    ? prepareWorkbookCandidate(base.state, ownData(prepared.state), registry, limits, now, budget, prepared.retainedPivots) : prepared;
  if (settled.status === "rejected") return {status: settled.status, code: settled.code, message: settled.message};
  try {
    const validation = validateCommandWrites(settled.status === "prepared" ? ownData(settled.state) : base.state, prepared.validationSteps ?? [], registry, limits, budget);
    if (validation.some(issue => issue.behavior === "reject"))
      return {status: "rejected", code: "dataValidation", message: "Cell input violates data validation.", feedback: {validation}};
    const effects: WorkbookStructuralChange[] = [];
    if (settled.status === "prepared") for (const item of command.kind === "workbook.batch" ? command.commands : [command]) {
      budget.charge("maxExpressionSteps", 1);
      if (item.kind === "sheet.spliceAxis") {
        budget.charge("maxMaterializedCells", 1);
        effects.push({sheetId: item.sheetId, axis: item.axis, operation: item.operation, index: item.index, count: item.count});
      }
    }
    return {...settled, effects, feedback: validation.length ? {validation} : undefined};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}

function prepareCommand(base: Version<WorkbookState>, command: Immutable<WorkbookCommand>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget, commandBase: Immutable<WorkbookState>): OperationPreparation {
  try {
    const rejected = checkDefinitionCommandProtection(command, {
      isProtected: id => Object.hasOwn(base.state.document.sheets, id) && base.state.document.sheets[id].protection !== undefined,
      tableSheetId: id => Object.hasOwn(base.state.document.tables, id) ? base.state.document.tables[id].sheetId : undefined,
    }, budget);
    if (rejected) return rejected;
    const pivotRejected = checkPivotCommandProtection(command, {
      canUsePivot: id => !Object.hasOwn(base.state.document.sheets, id)
        || !base.state.document.sheets[id].protection || base.state.document.sheets[id].protection!.permissions.pivotTables,
      pivotSheetId: id => Object.hasOwn(base.state.document.pivotTables, id) ? base.state.document.pivotTables[id].sheetId : undefined,
      sourcePivotSheets: function* (id) {
        for (const pivotId in base.state.document.pivotTables) {
          if (!Object.hasOwn(base.state.document.pivotTables, pivotId)) continue;
          budget.charge("maxCellReads", 1);
          const pivot = base.state.document.pivotTables[pivotId];
          if (pivot.sourceId === id) yield pivot.sheetId;
        }
      },
    }, budget);
    if (pivotRejected) return pivotRejected;
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
  if (command && (command.kind === "sheet.setDimensions" || command.kind === "sheet.setAxisVisibility")
    && typeof command.sheetId === "string" && Object.hasOwn(base.state.document.sheets, command.sheetId)
    && (command.axis === "row" || command.axis === "column") && Array.isArray(command.writes) && command.writes.length) {
    const protection = base.state.document.sheets[command.sheetId].protection;
    if (protection && !protection.permissions[command.axis === "row" ? "formatRows" : "formatColumns"])
      return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing this axis."};
  }
  if (command && (command.kind === "cells.write" || command.kind === "cells.format" || command.kind === "cells.borders" || command.kind === "cells.annotate")
    && typeof command.sheetId === "string" && Object.hasOwn(base.state.document.sheets, command.sheetId)) {
    const sheet = base.state.document.sheets[command.sheetId];
    try {
      const rejected = checkCellCommandProtection(sheet.protection, sheet.cells, command, budget);
      if (rejected) return rejected;
    } catch (error) {
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      throw error;
    }
  }
  let prepared: OperationPreparation;
  try {prepared = prepareCommandCore(base, command, registry, limits, now, budget, commandBase);}
  catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
  if (prepared.status === "rejected") return prepared;
  // Derived commands retain their concrete write intents for final validation,
  // including when later batch members move or overwrite the affected cells.
  const validationSteps = prepared.validationSteps ?? (command.kind === "workbook.batch" ? prepared.validationSteps
    : command.kind === "cells.write" || command.kind === "cells.merge" || prepared.rowPermutation
      ? ownData([{command, ...(prepared.rowPermutation ? {rowPermutation: prepared.rowPermutation} : {})}]) : undefined);
  if (prepared.status === "unchanged") return {...prepared, validationSteps};
  // Every private command result must have consistent semantic ownership before
  // another batch member can delete/rewrite its former owner. Full calculation
  // and visibility feedback still settle once at the outer command boundary.
  try { return {status: "prepared", state: preparePivotFormatScopes(ownData(prepared.state), budget), validationSteps,
    ...(prepared.retainedPivots ? {retainedPivots: prepared.retainedPivots} : {})}; }
  catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}

function prepareCommandCore(base: Version<WorkbookState>, command: Immutable<WorkbookCommand>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget, commandBase: Immutable<WorkbookState>): OperationPreparation {
  if (!command || typeof command !== "object" || Array.isArray(command)) {
    return { status: "rejected", code: "invalidCommand", message: "Expected a workbook command." };
  }
  const document = base.state.document;
  switch (command.kind) {
    case "sheet.spliceAxis": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (command.axis !== "row" && command.axis !== "column")
        return {status: "rejected", code: "invalidStructuralEdit", message: "Expected a row or column axis."};
      return prepareStructuralCandidate(base.state, command.sheetId, command.axis === "row" ? "row" : "col",
        command.operation, command.index, command.count, registry, limits, now, budget);
    }
    case "sheet.setPrintSettings": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing print settings."};
      try {
        const printSettings = command.settings === null ? undefined
          : decodeDocumentPrintSettings(command.settings, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        if (equalData(printSettings, sheet.printSettings)) return {status: "unchanged"};
        const {printSettings: _old, ...rest} = sheet;
        const next = printSettings ? {...rest, printSettings} : rest;
        return {status: "prepared", state: ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: next}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidPrintSettings", message: error.message};
        throw error;
      }
    }
    case "slicer.setPresentation":
      return prepareSlicerPresentation(base.state, command, budget);
    case "slicer.setConnections":
      return prepareSlicerConnections(commandBase, base.state, command, registry, limits, now, budget);
    case "slicer.setSelection":
      return prepareSlicerSelectionCommand(commandBase, base.state, command, registry, limits, now, budget);
    case "slicer.create":
      return prepareSlicerCreation(base.state, command, budget);
    case "slicer.delete":
      return prepareSlicerDeletion(commandBase, base.state, command.objectIds, registry, limits, now, budget);
    case "chart.create": case "chart.update": case "chart.delete":
    case "image.create": case "image.update": case "image.delete":
      return prepareVisualObjectEdit(base.state, command, budget);
    case "outline.create": case "outline.setCollapsed": case "outline.remove":
      return prepareOutlineEdit(base.state, command, registry, limits, now, budget);
    case "cells.merge": case "cells.unmerge": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Remove worksheet protection before changing merges."};
      try {
        const result = prepareCellMerges({cells: sheet.cells, calculated: base.state.calculation.cells[sheet.id] ?? null,
          merges: sheet.merges, grid: {rows: sheet.gridRows, cols: sheet.gridCols}, blocked: (function* () {
            for (const id in document.tables) {
              budget.charge("maxCellReads", 1);
              if (Object.hasOwn(document.tables, id) && document.tables[id].sheetId === sheet.id) yield document.tables[id].range;
            }
            for (const region of base.state.calculation.generated[sheet.id]?.regions ?? []) yield region.range;
          })()}, command, budget);
        if (result.merges === sheet.merges && !result.changes.length) return {status: "unchanged"};
        return prepareCalculatedState(ownData({...base.state, document: {...document, sheets: {...document.sheets,
          [sheet.id]: {...sheet, cells: result.cells, merges: result.merges}}}}), {[sheet.id]: result.changes}, registry, limits, now, budget);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidMerge", message: error.message};
        throw error;
      }
    }
    case "sheet.protect": case "sheet.unprotect": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      try {
        const result = prepareSheetProtection(sheet.protection, command, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        if (result.status !== "prepared") return result;
        const {protection: _old, ...rest} = sheet;
        const next = result.protection ? {...rest, protection: result.protection} : rest;
        return {status: "prepared", state: ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: next}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidProtection", message: error.message};
        throw error;
      }
    }
    case "cells.annotate": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId];
      try {
        const prepared = prepareCellAnnotations(sheet.cells, command.writes, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        if (!prepared.changes.length) return {status: "unchanged"};
        return {status: "prepared", state: ownData({...base.state, document: {...document,
          sheets: {...document.sheets, [sheet.id]: {...sheet, cells: prepared.cells}}}})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellAnnotation", message: error.message};
        throw error;
      }
    }
    case "dataValidation.create": case "dataValidation.update": case "dataValidation.remove":
      return prepareDataValidationEdit(base.state, command, budget);
    case "conditionalFormat.create": case "conditionalFormat.update":
      return prepareConditionalFormatEdit(base.state, command, registry, budget);
    case "conditionalFormat.remove": case "conditionalFormat.reorder": case "conditionalFormat.clearRanges": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId], current = sheet.conditionalFormats ?? [];
      try {
        const conditionalFormats = command.kind === "conditionalFormat.clearRanges"
          ? prepareConditionalFormatClear(current, command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget)
          : command.kind === "conditionalFormat.remove"
          ? prepareConditionalFormatRemoval(current, command.ruleIds, budget)
          : prepareConditionalFormatOrder(current, command.ruleIds, budget);
        if (conditionalFormats === current) return {status: "unchanged"};
        return {status: "prepared", state: ownData({...base.state, document: {...document,
          sheets: {...document.sheets, [sheet.id]: {...sheet, conditionalFormats}},
        }})};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidConditionalFormat", message: error.message};
        throw error;
      }
    }
    case "table.setStyle": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      try {
        const table = document.tables[command.tableId], next = prepareTableStyle(table, command.options);
        if (next === table) return {status: "unchanged"};
        return prepareCalculatedState(ownData({...base.state, document: {...document, tables: {...document.tables, [table.id]: next}}}),
          {}, registry, limits, now, budget, true, {includeVolatile: false});
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTableStyle", message: error.message};
        throw error;
      }
    }
    case "table.resizeColumns": return prepareTableColumnResizeCommand(base.state, command, registry, limits, now, budget);
    case "table.resizeRows": return prepareTableRowResizeCommand(base.state, command, registry, limits, now, budget);
    case "table.setTotalsVisible": case "table.setColumnTotal": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const table = document.tables[command.tableId], sheet = document.sheets[table.sheetId];
      if (!sheet) return {status: "rejected", code: "missingSheet", message: "The table worksheet does not exist."};
      try {
        const prepared = command.kind === "table.setTotalsVisible"
          ? prepareTableTotalGeometry(table, command.visible, {sheet, tables: Object.values(document.tables),
            calculated: base.state.calculation.cells[sheet.id] ?? null, generated: base.state.calculation.generated[sheet.id]}, budget)
          : {table: prepareTableColumnTotal(table, command.columnId, command.total), cells: sheet.cells, changes: []};
        if (command.kind === "table.setTotalsVisible" && prepared.table === table && !prepared.changes.length) return {status: "unchanged"};
        const totals = prepareTableTotalCells(prepared.table, prepared.cells, budget, command.kind === "table.setColumnTotal" ? command.columnId : undefined);
        if (prepared.table === table && !prepared.changes.length && !totals.changes.length) return {status: "unchanged"};
        return prepareCalculatedState(ownData({...base.state, document: {...document,
          tables: {...document.tables, [table.id]: prepared.table}, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: totals.cells}},
        }}), {[sheet.id]: [...prepared.changes, ...totals.changes]}, registry, limits, now, budget, true);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTableTotals", message: error.message};
        throw error;
      }
    }
    case "table.setColumnFormula": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const table = document.tables[command.tableId], sheet = document.sheets[table.sheetId];
      if (!sheet) return {status: "rejected", code: "missingSheet", message: "The table worksheet does not exist."};
      try {
        const result = prepareTableColumnFormula(table, sheet.cells, command.columnId, command.formula, command.overridePolicy, budget);
        if (result.table === table && !result.changes.length) return {status: "unchanged"};
        return prepareCalculatedState(ownData({...base.state, document: {...document,
          tables: {...document.tables, [table.id]: result.table}, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: result.cells}},
        }}), {[sheet.id]: result.changes}, registry, limits, now, budget, true);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidColumnFormula", message: error.message};
        throw error;
      }
    }
    case "range.sort": case "table.sort":
      return prepareSort(base.state, command, registry, limits, now, budget);
    case "sheet.setAxisVisibility": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (command.axis !== "row" && command.axis !== "column") return {status: "rejected", code: "invalidAxisVisibility", message: "Expected a row or column axis."};
      const sheet = document.sheets[command.sheetId], field = command.axis === "row" ? "hiddenRows" : "hiddenColumns";
      const current = sheet[field] ?? {};
      try {
        const next = prepareAxisVisibility(current, command.axis === "row" ? sheet.gridRows : sheet.gridCols, command.writes, budget);
        if (next === current) return {status: "unchanged"};
        const candidate = ownData({...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, [field]: next}}}});
        return command.axis === "column" ? {status: "prepared", state: candidate}
          : prepareCalculatedState(candidate, {}, registry, limits, now, budget, true, {visibilityChanged: true});
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidAxisVisibility", message: error.message};
        throw error;
      }
    }
    case "filter.set": case "filter.remove": {
      const target = command.target;
      if (!target || (target.kind !== "range" && target.kind !== "table") || typeof target.sheetId !== "string" || !Object.hasOwn(document.sheets, target.sheetId))
        return {status: "rejected", code: "invalidFilterTarget", message: "Expected an existing worksheet filter target."};
      const sheet = document.sheets[target.sheetId];
      const filterId = target.kind === "range" && target.filterId !== undefined ? target.filterId : "default";
      if (typeof filterId !== "string" || !filterId.length) return {status: "rejected", code: "invalidFilterTarget", message: "Expected a nonempty filter ID."};
      const current = sheet.filters && Object.hasOwn(sheet.filters, filterId) ? sheet.filters[filterId] : undefined;
      const table = target.kind === "table" && typeof target.tableId === "string" && Object.hasOwn(document.tables, target.tableId) ? document.tables[target.tableId] : undefined;
      if (target.kind === "table" && (!table || table.sheetId !== target.sheetId)) return {status: "rejected", code: "invalidFilterTarget", message: "The table does not belong to the target worksheet."};
      if (command.kind === "filter.remove") {
        const protectedFilter = checkFilterProtection(sheet.protection, "remove", table ? !!table.filter : !!current);
        if (protectedFilter) return protectedFilter;
        if (table) {
          if (!table.filter) return {status: "unchanged"};
          const {filter: _removed, ...next} = table;
          return {status: "prepared", state: {...base.state, document: {...document, tables: {...document.tables, [table.id]: next}}}};
        }
        if (!current) return {status: "unchanged"};
        const remaining = {...sheet.filters}; delete remaining[filterId];
        const {filters: _removed, ...withoutFilters} = sheet;
        const next = Object.keys(remaining).length ? {...sheet, filters: remaining} : withoutFilters;
        return {status: "prepared", state: {...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: next}}}};
      }
      if (table && (command.range !== undefined || command.hasHeaders !== undefined || command.hasTotals !== undefined)) return {status: "rejected", code: "invalidFilterRange", message: "A table filter uses its table geometry."};
      if (table?.style?.showHeaderRow === false) return {status: "rejected", code: "invalidFilterTarget", message: "Show table headers before applying a filter."};
      try {
        const filter = prepareFilterDefinition(table?.range ?? command.range ?? current?.range, {rows: sheet.gridRows, cols: sheet.gridCols}, command.criteria, budget);
        if (table) {
          const protectedFilter = checkFilterProtection(sheet.protection, "criteria", !!table.filter);
          if (protectedFilter) return protectedFilter;
          const next = {...table.filter, criteria: filter.criteria};
          return equalData(next, table.filter) ? {status: "unchanged"} : {status: "prepared", state: {...base.state,
            document: {...document, tables: {...document.tables, [table.id]: {...table, filter: next}}}}};
        }
        const hasHeaders = command.hasHeaders === undefined ? current?.hasHeaders ?? true : command.hasHeaders;
        const hasTotals = command.hasTotals === undefined ? current?.hasTotals ?? false : command.hasTotals;
        if (typeof hasHeaders !== "boolean" || typeof hasTotals !== "boolean") throw new TypeError("Filter header and totals flags must be boolean.");
        const height = filter.range.end.row - filter.range.start.row + 1;
        if (Number(hasHeaders) + Number(hasTotals) > height) throw new TypeError("Filter headers and totals overlap.");
        const protectedFilter = checkFilterProtection(sheet.protection, "criteria", !!current, current ? {
          current: {range: current.range, hasHeaders: current.hasHeaders, hasTotals: current.hasTotals},
          next: {range: filter.range, hasHeaders, hasTotals},
        } : undefined);
        if (protectedFilter) return protectedFilter;
        const next = {...filter, hasHeaders, hasTotals,
          ...(current?.sort && equalData(current.range, filter.range) && hasHeaders === current.hasHeaders && hasTotals === current.hasTotals ? {sort: current.sort} : {})};
        return equalData(next, current) ? {status: "unchanged"} : {status: "prepared", state: {...base.state,
          document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, filters: {...sheet.filters, [filterId]: next}}}}}};
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof TypeError) return {status: "rejected", code: "invalidFilter", message: error.message};
        throw error;
      }
    }
    case "table.delete": {
      try {
        const removed = prepareTableRemoval({ids: command.tableIds, tables: document.tables, sources: Object.values(document.pivotSources),
          referencedSourceIds: [...Object.values(document.pivotTables).map(pivot => pivot.sourceId),
            ...Object.values(document.sheetObjects).flatMap(object => object.kind === "slicer" ? [object.slicer.sourceId] : [])]}, budget);
        if (removed.status === "rejected") return removed;
        if (!removed.tableIds.length) return {status: "unchanged"};
        const ids = new Set(removed.tableIds), sourceIds = new Set(removed.sourceIds);
        const removedTables = removed.tableIds.map(id => document.tables[id]);
        const tables = Object.fromEntries(Object.entries(document.tables).filter(([id]) => !ids.has(id)));
        const rewritten = prepareFormulaRewrite({sheets: document.sheets, names: document.namedRanges, tables,
          programs: base.state.calculation.programs, budget,
          bindingTransform: {kind: "invalidateTableColumns", tables: removedTables.map(table => ({sheetId: table.sheetId,
            tableName: table.name, range: table.range, columnNames: [], entireTable: true}))},
          rewrite: (formula, owner) => {
            for (const table of removedTables) formula = invalidateTableColumnRefsInFormula(formula, {tableName: table.name, columnNames: [], invalidateEntireTable: true,
              includeImplicit: owner.tableId === table.id || (owner.sheetId === table.sheetId && owner.cell !== undefined && isCoordInBounds(normalizeBounds(table.range), owner.cell))});
            return formula;
          }});
        const objects = prepareSheetObjectRemoval({objects: document.sheetObjects, removedTables: removed.tableIds, removedPivots: []});
        return prepareCalculatedState(ownData({...base.state, document: {...document, sheets: rewritten.sheets, tables: rewritten.tables,
          namedRanges: rewritten.names, sheetObjects: objects.objects,
          pivotSources: Object.fromEntries(Object.entries(document.pivotSources).filter(([id]) => !sourceIds.has(id)))}}), rewritten.changes, registry, limits, now, budget);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "table.rename": {
      if (typeof command.tableId !== "string" || !Object.hasOwn(document.tables, command.tableId))
        return {status: "rejected", code: "missingTable", message: "The table does not exist."};
      const table = document.tables[command.tableId];
      const named = prepareTableName(command.name, [...Object.values(document.namedRanges).map(range => range.name),
        ...Object.values(document.tables).filter(other => other.id !== table.id).map(other => other.name)]);
      if (named.status === "rejected") return named;
      if (named.name === table.name) return {status: "unchanged"};
      try {
        const rewritten = prepareFormulaRewrite({sheets: document.sheets, programs: base.state.calculation.programs,
          names: document.namedRanges, tables: document.tables, budget,
          bindingTransform: {kind: "renameTable", oldName: table.name, newName: named.name},
          rewrite: formula => renameTableRefsInFormula(formula, table.name, named.name)});
        return prepareCalculatedState(ownData({...base.state, document: {...document, sheets: rewritten.sheets,
          namedRanges: rewritten.names, tables: {...rewritten.tables, [table.id]: {...rewritten.tables[table.id], name: named.name}}}}),
          rewritten.changes, registry, limits, now, budget);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "table.create": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const next = base.state.identities.nextTable;
      if (!Number.isSafeInteger(next + 1)) return {status: "rejected", code: "identityLimit", message: "Table identity space exhausted."};
      const id = `table-${next}`;
      if (Object.hasOwn(document.tables, id)) throw new Error("Table allocator invariant violated.");
      try {
        const prepared = prepareTableCreation({id, sheet: document.sheets[command.sheetId], tables: Object.values(document.tables),
          definedNames: Object.values(document.namedRanges).map(range => range.name), generated: base.state.calculation.generated[command.sheetId],
          calculated: base.state.calculation.cells[command.sheetId] ?? null}, command, budget);
        if (prepared.status === "rejected") return prepared;
        const sheet = document.sheets[command.sheetId];
        const editor = new CellEditor<AuthoredCell>(sheet.cells);
        writeTableHeaderCells(editor, prepared.table, budget);
        const headers = editor.finish();
        return prepareCalculatedState(ownData({...base.state, identities: {...base.state.identities, nextTable: next + 1},
          document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, cells: headers.cells}},
            tables: {...document.tables, [id]: prepared.table}}}), {[sheet.id]: headers.changes}, registry, limits, now, budget, true);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "pivot.rename": {
      if (typeof command.pivotId !== "string" || !Object.hasOwn(document.pivotTables, command.pivotId))
        return {status: "rejected", code: "missingPivot", message: "The PivotTable does not exist."};
      const pivot = document.pivotTables[command.pivotId];
      const named = preparePivotName(command.name, Object.values(document.pivotTables).filter(other => other.id !== pivot.id).map(other => other.name));
      if (named.status === "rejected") return named;
      if (named.name === pivot.name) return {status: "unchanged"};
      return {status: "prepared", state: {...base.state, document: {...document,
        pivotTables: {...document.pivotTables, [pivot.id]: {...pivot, name: named.name}}}}};
    }
    case "pivot.deleteSources": {
      if (!Array.isArray(command.sourceIds) || command.sourceIds.some(id => typeof id !== "string" || !id.length))
        return {status: "rejected", code: "invalidPivotSourceDeletion", message: "Expected a list of Pivot source IDs."};
      const ids = new Set(command.sourceIds);
      if (!ids.size) return {status: "unchanged"};
      for (const id of ids) if (!Object.hasOwn(document.pivotSources, id))
        return {status: "rejected", code: "missingPivotSource", message: "The Pivot source does not exist."};
      if (Object.values(document.pivotTables).some(pivot => ids.has(pivot.sourceId))
        || Object.values(document.sheetObjects).some(object => object.kind === "slicer" && ids.has(object.slicer.sourceId)))
        return {status: "rejected", code: "pivotSourceInUse", message: "The source is still referenced by a PivotTable or slicer."};
      const pivotSources = Object.fromEntries(Object.entries(document.pivotSources).filter(([id]) => !ids.has(id)));
      return {status: "prepared", state: {...base.state, document: {...document, pivotSources}}};
    }
    case "pivot.setSources":
      return preparePivotSourceEdit(commandBase, base.state, command, registry, limits, now, budget);
    case "pivot.setPlacements":
      return preparePivotMovement(base.state, command, registry, limits, now, budget);
    case "pivot.delete":
      return preparePivotDeletion(commandBase, base.state, command.pivotIds, registry, limits, now, budget);
    case "pivot.setDefinitions":
      return preparePivotDefinitionEdit(commandBase, base.state, command, registry, limits, now, budget);
    case "pivot.create":
      return preparePivotCreation(commandBase, base.state, command, registry, limits, now, budget);
    case "pivot.refresh": {
      if (!Array.isArray(command.pivotIds) || command.pivotIds.some(id => typeof id !== "string" || id.length === 0)) {
        return {status: "rejected", code: "invalidPivotRefresh", message: "Expected a list of PivotTable IDs."};
      }
      if (!command.pivotIds.length) return {status: "unchanged"};
      return prepareSettledPivotRefresh(commandBase, base.state, command.pivotIds, registry, limits, now, budget);
    }
    case "workbook.recalculate": {
      if (command.mode !== "all" && command.mode !== "volatile") return { status: "rejected", code: "invalidRecalculation", message: "Invalid recalculation mode." };
      return prepareCalculatedState(base.state, {}, registry, limits, now, budget, command.mode === "volatile");
    }
    case "workbook.setSettings": {
      let settings: ReturnType<typeof prepareSettings>;
      try { settings = prepareSettings(document.settings, command.settings); }
      catch (error) {
        if (error instanceof TypeError || error instanceof RangeError) return { status: "rejected", code: "invalidSettings", message: error.message };
        throw error;
      }
      if (settings === document.settings) return { status: "unchanged" };
      if (settings.workbookName && Object.values(document.sheets).some(sheet => sheet.name.trim().toUpperCase() === settings.workbookName!.toUpperCase())) {
        return { status: "rejected", code: "qualifierConflict", message: "Workbook name conflicts with a worksheet name." };
      }
      const previousName = document.settings.workbookName;
      if (previousName && settings.workbookName && previousName !== settings.workbookName) {
        const nextName = settings.workbookName;
        const rewritten = prepareFormulaRewrite({ sheets: document.sheets, names: document.namedRanges, tables: document.tables,
          programs: base.state.calculation.programs, budget, bindingTransform: {kind: "renameWorkbook", oldName: previousName, newName: nextName},
          rewrite: formula => renameNamedRangeQualifierRefsInFormula(formula, previousName, nextName, { functionRegistry: registry }),
        });
        return prepareCalculatedState({ ...base.state, document: { ...document, settings,
          sheets: rewritten.sheets, namedRanges: rewritten.names, tables: rewritten.tables } }, rewritten.changes, registry, limits, now, budget);
      }
      return prepareCalculatedState({ ...base.state, document: { ...document, settings } }, {}, registry, limits, now, budget);
    }
    case "name.setPivotResult": {
      if (typeof command.pivotId !== "string" || !Object.hasOwn(document.pivotTables, command.pivotId))
        return {status: "rejected", code: "invalidName", message: "The PivotTable does not exist."};
      const pivot = document.pivotTables[command.pivotId], layout = base.state.calculation.pivots[command.pivotId]?.layout;
      if (!layout?.width || !layout.height) return {status: "rejected", code: "invalidName", message: "The PivotTable has no result rectangle."};
      const result = prepareName(document.namedRanges, document.sheetOrder, Object.values(document.tables).map(table => table.name),
        {kind: "name.setRange", name: command.name, sheetId: pivot.sheetId, start: pivot.anchor,
          end: {row: pivot.anchor.row + layout.height - 1, col: pivot.anchor.col + layout.width - 1},
          scope: command.scope, comment: command.comment}, registry);
      if (result.status === "rejected") return result;
      const key = getNamedRangeStorageKey(command.name, command.scope);
      const name = ownData({...result.names[key], source: {kind: "pivotTableResult" as const, pivotTableId: pivot.id}});
      if (Object.hasOwn(document.namedRanges, key) && equalData(document.namedRanges[key], name)) return {status: "unchanged"};
      return prepareCalculatedState({...base.state, document: {...document, namedRanges: {...result.names, [key]: name}}}, {}, registry, limits, now, budget);
    }
    case "name.setFormula":
    case "name.setRange":
    case "name.remove": {
      const result = prepareName(document.namedRanges, document.sheetOrder, Object.values(document.tables).map(table => table.name), command, registry);
      if (result.status === "rejected") return result;
      if (result.names === document.namedRanges) return { status: "unchanged" };
      return prepareCalculatedState({ ...base.state, document: { ...document, namedRanges: result.names } }, {}, registry, limits, now, budget);
    }
    case "workbook.batch": {
      if (!Array.isArray(command.commands) || command.commands.some(child => child && Object.is(child.kind, "workbook.batch"))) {
        return { status: "rejected", code: "invalidBatch", message: "Expected a flat list of workbook commands." };
      }
      let state = base.state;
      let changed = false;
      const validationSteps: Immutable<ValidationStep>[] = [];
      const retainedPivots: Record<string, Immutable<CalculatedPivot>> = Object.create(null);
      for (const child of command.commands) {
        const result = prepareCommand({ ...base, state }, child, registry, limits, now, budget, commandBase);
        if (result.status === "rejected") return result;
        if (result.validationSteps) for (const step of result.validationSteps) {budget.charge("maxMaterializedCells", 1); validationSteps.push(step);}
        if (result.retainedPivots) for (const [id, pivot] of Object.entries(result.retainedPivots)) {
          budget.charge("maxMaterializedCells", 1); retainedPivots[id] = pivot;
        }
        if (result.status === "prepared") { state = ownData(result.state); changed = true; }
      }
      return changed ? { status: "prepared", state, validationSteps: ownData(validationSteps), retainedPivots: ownData(retainedPivots) } : { status: "unchanged", validationSteps: ownData(validationSteps) };
    }
    case "sheet.setDimensions": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      const sheet = document.sheets[command.sheetId], key = command.axis === "row" ? "rowHeights" : "columnWidths";
      try {
        const dimensions = prepareSheetDimensions(sheet[key], command.axis === "row" ? sheet.gridRows : sheet.gridCols, command.axis, command.writes, budget);
        if (dimensions === sheet[key]) return {status: "unchanged"};
        return {status: "prepared", state: {...base.state, document: {...document, sheets: {...document.sheets, [sheet.id]: {...sheet, [key]: dimensions}}}}};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidSheetDimensions", message: error.message};
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "sheet.delete":
      return prepareSheetDeletion(commandBase, base.state, command.sheetId, registry, limits, now, budget);
    case "sheet.rename": {
      if (typeof command.name === "string" && document.settings.workbookName?.toUpperCase() === command.name.trim().toUpperCase()) {
        return { status: "rejected", code: "qualifierConflict", message: "Worksheet name conflicts with the workbook name." };
      }
      const sheet = typeof command.sheetId === "string" && Object.hasOwn(document.sheets, command.sheetId) ? document.sheets[command.sheetId] : undefined;
      if (!sheet) return { status: "rejected", code: "missingSheet", message: "The worksheet does not exist." };
      const validation = prepareSheetCreation({ id: sheet.id, name: command.name, grid: document.defaultGrid,
        existingNames: Object.values(document.sheets).filter(other => other.id !== sheet.id).map(other => other.name) });
      if (validation.status === "rejected") return validation;
      if (command.name === sheet.name) return { status: "unchanged" };
      const prepared = prepareSheetReferenceRename({ oldName: sheet.name, newName: command.name, renamedSheetId: sheet.id, budget,
        sheets: document.sheets, programs: base.state.calculation.programs, names: document.namedRanges, tables: document.tables });
      const sheets = { ...prepared.sheets, [sheet.id]: { ...prepared.sheets[sheet.id], name: command.name } };
      return prepareCalculatedState({ ...base.state,
        document: { ...document, sheets, namedRanges: prepared.names, tables: prepared.tables },
      }, prepared.changes, registry, limits, now, budget);
    }

    case "sheet.moveBefore": {
      const result = prepareSheetMove(document.sheetOrder, command.sheetId, command.beforeSheetId, budget);
      if (result.status === "rejected") return result;
      return result.order === document.sheetOrder ? {status: "unchanged"}
        : {status: "prepared", state: {...base.state, document: {...document, sheetOrder: result.order}}};
    }
    case "sheet.duplicate": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (command.beforeSheetId !== null && (typeof command.beforeSheetId !== "string" || !Object.hasOwn(document.sheets, command.beforeSheetId)))
        return {status: "rejected", code: "missingSheet", message: "The destination worksheet does not exist."};
      try { return prepareSheetCopy(base.state, command.sheetId, command.beforeSheetId, registry, limits, now, budget); }
      catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidSheetCopy", message: error.message};
        if (error instanceof RangeError) return {status: "rejected", code: "identityLimit", message: error.message};
        throw error;
      }
    }
    case "sheet.reorder": {
      const result = prepareSheetOrder(document.sheetOrder, command.sheetIds);
      if (result.status === "rejected") return result;
      return result.order === document.sheetOrder ? { status: "unchanged" }
        : { status: "prepared", state: { ...base.state, document: { ...document, sheetOrder: result.order } } };
    }
    case "sheet.create": {
      if (typeof command.name === "string" && document.settings.workbookName?.toUpperCase() === command.name.trim().toUpperCase()) {
        return { status: "rejected", code: "qualifierConflict", message: "Worksheet name conflicts with the workbook name." };
      }
      const index = command.index ?? document.sheetOrder.length;
      if (!Number.isSafeInteger(index) || index < 0 || index > document.sheetOrder.length) {
        return { status: "rejected", code: "invalidSheetIndex", message: "Invalid worksheet insertion index." };
      }
      const next = base.state.identities.nextSheet;
      if (!Number.isSafeInteger(next + 1)) return { status: "rejected", code: "identityLimit", message: "Worksheet identity space exhausted." };
      const id = `sheet-${next}`;
      if (Object.hasOwn(document.sheets, id)) throw new Error("Worksheet allocator invariant violated.");
      const result = prepareSheetCreation({ id, name: command.name,
        existingNames: Object.values(document.sheets).map(sheet => sheet.name), grid: document.defaultGrid });
      if (result.status === "rejected") return result;
      const sheets = { ...document.sheets, [id]: result.sheet };
      const namedRanges = prepareNameSheetCreation(document.namedRanges, document.sheets, result.sheet, budget);
      const sheetOrder = [...document.sheetOrder];
      sheetOrder.splice(index, 0, id);
      return prepareCalculatedState({ ...base.state,
        document: { ...document, sheets, sheetOrder, namedRanges },
        identities: { ...base.state.identities, nextSheet: next + 1 },
        calculation: { ...base.state.calculation,
          programs: { ...base.state.calculation.programs, [id]: null },
          filteredRows: { ...base.state.calculation.filteredRows, [id]: {} } },
      }, {}, registry, limits, now, budget);
    }

    case "cells.borderPreset": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const writes = prepareBorderPreset(command.ranges, command.preset, command.style,
          {rows: sheet.gridRows, cols: sheet.gridCols}, sheet.merges, budget);
        return prepareCommand(base, {kind: "cells.borders", sheetId: sheet.id, writes}, registry, limits, now, budget, commandBase);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellBorder", message: error.message};
        throw error;
      }
    }
    case "cells.borders": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (!Array.isArray(command.writes)) return {status: "rejected", code: "invalidCellBorder", message: "Expected cell border writes."};
      for (const write of command.writes) if (write && (base.state.calculation.generated[command.sheetId]?.regions ?? []).some(region => isCoordInBounds(normalizeBounds(region.range), write)))
        return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
      const sheet = document.sheets[command.sheetId];
      try {
        const prepared = prepareCellBorders(sheet.borderEdges, command.writes, base.state.identities.nextBorderOrder, budget);
        if (prepared.edges === sheet.borderEdges) return {status: "unchanged"};
        const sheets = {...document.sheets, [sheet.id]: {...sheet, borderEdges: prepared.edges,
          gridRows: Math.max(sheet.gridRows, prepared.requiredRows), gridCols: Math.max(sheet.gridCols, prepared.requiredCols)}};
        const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
        return {status: "prepared", state: {...base.state, identities: {...base.state.identities, nextBorderOrder: prepared.nextOrder},
          document: {...document, sheets, namedRanges}}};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellBorder", message: error.message};
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        if (error instanceof RangeError) return {status: "rejected", code: "borderOrderLimit", message: error.message};
        throw error;
      }
    }
    case "cells.formatRanges": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const writes = prepareRangeFormatting(command.ranges, command.format, {rows: sheet.gridRows, cols: sheet.gridCols}, budget, sheet.merges);
        return prepareCommand(base, {kind: "cells.format", sheetId: sheet.id, writes}, registry, limits, now, budget, commandBase);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellFormat", message: error.message};
        throw error;
      }
    }
    case "cells.format": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (!Array.isArray(command.writes) || command.writes.some(write => !write || ![write.row, write.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)))
        return {status: "rejected", code: "invalidCellFormat", message: "Formatting requires valid cell coordinates."};
      for (const write of command.writes) if ((base.state.calculation.generated[command.sheetId]?.regions ?? []).some(region => isCoordInBounds(normalizeBounds(region.range), write)))
        return {status: "rejected", code: "pivotResultCell", message: "Use Pivot formatting to change generated result cells."};
      const sheet = document.sheets[command.sheetId];
      try {
        const formatted = prepareCellFormatting(sheet.cells, command.writes, budget);
        if (!formatted.changes.length) return {status: "unchanged"};
        const sheets = {...document.sheets, [sheet.id]: {...sheet, cells: formatted.cells,
          gridRows: Math.max(sheet.gridRows, formatted.requiredRows), gridCols: Math.max(sheet.gridCols, formatted.requiredCols)}};
        const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
        return {status: "prepared", state: {...base.state, document: {...document, sheets, namedRanges}}};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidCellFormat", message: error.message};
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }
    case "cells.clearFormatting": case "cells.clearAll": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const content = command.kind === "cells.clearAll"
          ? prepareCommand(base, {...command, kind: "cells.clearContent"}, registry, limits, now, budget, commandBase)
          : {status: "unchanged" as const};
        if (content.status === "rejected") return content;
        const metadata = prepareClearRangeMetadata(content.status === "prepared" ? ownData(content.state) : base.state,
          command.sheetId, command.ranges, command.kind === "cells.clearAll" ? "all" : "formatting", budget);
        if (metadata.status === "rejected") return metadata;
        if (metadata.status === "unchanged") return content;
        const prepared = metadata.cellChanges?.length
          ? prepareCalculatedState(ownData(metadata.state), {[command.sheetId]: metadata.cellChanges}, registry, limits, now, budget, true)
          : metadata;
        return {...prepared, validationSteps: "validationSteps" in content ? content.validationSteps : undefined};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidRangeClear", message: error.message};
        throw error;
      }
    }
    case "cells.clearContent": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const targets = prepareRangeTargets(command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget, sheet.merges);
        for (const target of targets) for (const region of base.state.calculation.generated[sheet.id]?.regions ?? []) {
          budget.charge("maxCellReads", 1);
          if (isCoordInBounds(normalizeBounds(region.range), target))
            return {status: "rejected", code: "pivotResultCell", message: "Edit the PivotTable definition or source to change generated results."};
        }
        const writes = prepareClearContent(targets, base.state.calculation.cells[sheet.id] ?? null, budget);
        const protection = checkCellCommandProtection(sheet.protection, sheet.cells, {kind: "cells.write", sheetId: sheet.id,
          writes: targets.map(target => {budget.charge("maxMaterializedCells", 1); return {...target, input: ""};})}, budget);
        if (protection) return protection;
        const changedWrites = writes.filter(write => {
          budget.charge("maxCellReads", 1);
          const previous = readStoredCell<AuthoredCell>(sheet.cells, write.row, write.col);
          return previous.present && (previous.value.content.kind === "formula"
            || previous.value.content.input !== "" || previous.value.content.value !== null || previous.value.content.source !== undefined);
        });
        const writeCommand = {kind: "cells.write" as const, sheetId: sheet.id, writes};
        const operation = prepareCommand(base, {...writeCommand, writes: changedWrites}, registry, limits, now, budget, commandBase);
        if (operation.status === "rejected") return operation;
        // Empty selected cells still participate in validation even when their
        // authored content already needs no change.
        const prepared = {...operation, validationSteps: ownData([{command: writeCommand}])};
        if (prepared.status !== "prepared") return prepared;
        const next = prepared.state.document, cleared = next.sheets[sheet.id];
        const cells = retainClearedCellFormats(sheet.cells, cleared.cells, writes, budget);
        return {...prepared, state: {...prepared.state, document: {...next, sheets: {...next.sheets, [sheet.id]: {...cleared, cells}}}}};
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidClearContent", message: error.message};
        throw error;
      }
    }
    case "cells.trimWhitespace": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      try {
        const sheet = document.sheets[command.sheetId];
        const writes = prepareTrimWhitespace(sheet.cells, command.ranges, {rows: sheet.gridRows, cols: sheet.gridCols}, budget);
        return prepareCommand(base, {kind: "cells.write", sheetId: sheet.id, writes}, registry, limits, now, budget, commandBase);
      } catch (error) {
        if (error instanceof TypeError) return {status: "rejected", code: "invalidTrimWhitespace", message: error.message};
        throw error;
      }
    }
    case "cells.write": {
      if (command.expectedRevision !== undefined) {
        if (!Number.isSafeInteger(command.expectedRevision) || command.expectedRevision < 0)
          return {status: "rejected", code: "invalidRevision", message: "Expected a nonnegative workbook revision."};
        if (command.expectedRevision !== base.revision)
          return {status: "rejected", code: "staleRevision", message: "The workbook changed since this edit began."};
      }
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) {
        return { status: "rejected", code: "missingSheet", message: "The worksheet does not exist." };
      }
      if (!Array.isArray(command.writes) || command.writes.some(write => !write || typeof write.input !== "string"
        || write.interpretation !== undefined && write.interpretation !== "auto" && write.interpretation !== "text"
        || !Number.isSafeInteger(write.row) || write.row < 0 || write.row >= Number.MAX_SAFE_INTEGER
        || !Number.isSafeInteger(write.col) || write.col < 0 || write.col >= Number.MAX_SAFE_INTEGER)) {
        return { status: "rejected", code: "invalidCellWrite", message: "Cell writes require text and valid coordinates." };
      }
      for (const write of command.writes) {
        for (const merge of Object.values(document.sheets[command.sheetId].merges)) {
          budget.charge("maxCellReads", 1);
          if (isCoordInBounds(normalizeBounds(merge), write) && (write.row !== merge.start.row || write.col !== merge.start.col))
            return {status: "rejected", code: "mergedCell", message: "Edit the merge anchor to change merged content."};
        }
        if ((base.state.calculation.generated[command.sheetId]?.regions ?? []).some(region => isCoordInBounds(normalizeBounds(region.range), write))) {
          return {status: "rejected", code: "pivotResultCell", message: "Edit the PivotTable definition or source to change generated results."};
        }
        const calculated = readStoredCell<CalculatedCell>(base.state.calculation.cells[command.sheetId] ?? null, write.row, write.col);
        if (calculated.present && calculated.value.spill?.kind === "child") {
          return { status: "rejected", code: "spillChild", message: "Edit the formula anchor to change a spilled array." };
        }
      }
      const sheet = document.sheets[command.sheetId];
      const prepared = prepareCellInputs(sheet.cells, command.writes, document.settings, registry);
      if (prepared.changes.length === 0) return { status: "unchanged" };
      const sheets = { ...document.sheets, [command.sheetId]: {
        ...sheet, cells: prepared.cells,
        gridRows: Math.max(sheet.gridRows, prepared.requiredRows), gridCols: Math.max(sheet.gridCols, prepared.requiredCols),
      } };
      try {
        const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
        const totalOverrides = prepareTableTotalOverrides(document.tables, command.sheetId, prepared.changes, budget);
        const overrides = prepareTableFormulaOverrides(totalOverrides, command.sheetId, prepared.changes, budget);
        const headers = prepareTableHeaders(overrides, command.sheetId, prepared.cells, prepared.changes, budget);
        if (sheet.protection && headers.renamed.length)
          return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing table headers."};
        if (!headers.changes.length && !headers.renamed.length)
          return prepareCalculatedState({...base.state, document: {...document, sheets, namedRanges, tables: headers.tables}}, {[command.sheetId]: prepared.changes}, registry, limits, now, budget, true);
        sheets[command.sheetId] = {...sheets[command.sheetId], cells: headers.cells};
        // Reconcile private input parsing and header normalization against the
        // original cells. Temporary formulas must never enter the formula plan.
        const normalized = new CellEditor<AuthoredCell>(sheet.cells);
        for (const change of [...prepared.changes, ...headers.changes]) {
          const final = readStoredCell<AuthoredCell>(headers.cells, change.row, change.col);
          const original = readStoredCell<AuthoredCell>(sheet.cells, change.row, change.col);
          if (equalData(final, original)) continue;
          if (final.present) normalized.set(change.row, change.col, final.value);
          else normalized.delete(change.row, change.col);
        }
        const settled = normalized.finish();
        sheets[command.sheetId] = {...sheets[command.sheetId], cells: settled.cells};
        if (!settled.changes.length && !headers.renamed.length) return {status: "unchanged"};
        if (headers.renamed.length) {
          const rewritten = prepareFormulaRewrite({sheets, programs: base.state.calculation.programs, names: namedRanges,
            tables: headers.tables, additionalCells: {[command.sheetId]: settled.changes}, budget,
            bindingTransform: {kind: "renameTableColumns", tables: headers.renamed.map(({table, renames}) => ({
              sheetId: table.sheetId, tableName: table.name, range: table.range, renames}))},
            rewrite: (formula, owner) => {
              for (const {table, renames} of headers.renamed) {
                const includeImplicit = owner.tableId === table.id || (owner.sheetId === table.sheetId && owner.cell !== undefined && isCoordInBounds(normalizeBounds(table.range), owner.cell));
                formula = renameTableColumnsRefsInFormula(formula, {tableName: table.name, renames, includeImplicit});
              }
              return formula;
            }});
          const changes = {...rewritten.changes, [command.sheetId]: [...settled.changes, ...(rewritten.changes[command.sheetId] ?? [])]};
          return prepareCalculatedState(ownData({...base.state, document: {...document, sheets: rewritten.sheets,
            tables: rewritten.tables, namedRanges: rewritten.names}}), changes, registry, limits, now, budget);
        }
        return prepareCalculatedState({...base.state, document: {...document, sheets, namedRanges, tables: headers.tables}}, {[command.sheetId]: settled.changes}, registry, limits, now, budget, true);
      } catch (error) {
        if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
        throw error;
      }
    }

    case "workbook.rememberColor": {
      if (!normalizeDocumentColor(command.color)) return { status: "rejected", code: "invalidColor", message: "Invalid custom color." };
      const customColors = prepareCustomColor(document.customColors, command.color);
      return customColors === document.customColors ? { status: "unchanged" }
        : { status: "prepared", state: { ...base.state, document: { ...document, customColors } } };
    }
    case "sheet.setVisibility":
    case "sheet.setGridlines":
    case "sheet.setTabColor":
    case "sheet.setFreeze": {
      if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) {
        return { status: "rejected", code: "missingSheet", message: "The worksheet does not exist." };
      }
      const sheet = document.sheets[command.sheetId];
      if (command.kind === "sheet.setVisibility" && command.visibility === "hidden"
        && !document.sheetOrder.some(id => id !== sheet.id && document.sheets[id].visibility !== "hidden")) {
        return { status: "rejected", code: "lastVisibleSheet", message: "A workbook must retain a visible worksheet." };
      }
      const result = prepareSheetPresentation(sheet, command);
      if (result.status === "rejected") return result;
      return result.sheet === sheet ? { status: "unchanged" } : {
        status: "prepared",
        state: { ...base.state, document: { ...document, sheets: { ...document.sheets, [sheet.id]: result.sheet } } },
      };
    }
    default:
      return { status: "rejected", code: "unknownCommand", message: "Unknown workbook command." };
  }
}
