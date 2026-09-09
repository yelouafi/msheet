import { type BorderEdgeOwner, type BorderEdgePatch, type CellCoord, type CellData, type CellFormat, type CellFormatPatch, type CellHyperlink, type CellValueInputFallback, type CellWrite, type CellWriteBase, type CellWriteResult, type ConditionalFormatNormalizationOptions, type ConditionalFormatPivotScope, type ConditionalFormatRule, type ConditionalFormatRuleInput, type DataValidationBooleanRuleInput, type DataValidationCheckResult, type DataValidationCustomFormulaRuleInput, type DataValidationError, type DataValidationListRuleInput, type DataValidationListSource, type DataValidationNumericMode, type DataValidationNumericRuleInput, type DataValidationOperand, type DataValidationRule, type DataValidationRuleInput, type DataValidationSourceResolution, type DataValidationWarning, type DocumentMutationOptions, MAX_BATCH_PARSE_CACHE_SIZE, MIN_BULK_CELL_WRITE_COUNT, PREPARED_CELL_INPUT_KIND, type ParseCellInputOptions, type PreparedCellInputBatch, type PreparedCellInputBatchTask, type RectBounds, type SelectionRange, type SheetBorderEdgePatch, type SpreadsheetDocumentState, type TableAutoExpansionCellEdit, type WorkbookFillOptions, type WorkbookFillResult, type WorkbookRangeFillMetadataPlan, type Worksheet, type WriteCellsOptions, applyCellContentWriteMetadata, boundsContainCoord, boundsToRegion, buildCommittedCellInput, cellKey, cloneCellFormat, cloneCellHyperlink, cloneDocument, cloneDocumentCell, clonePivotCellValue, createBorderStyle, createCellDataFromInput, createOwnedPreparedCellInputCommand, createPreparedLiteralCellData, createWorkbookFillPlan, doBoundsIntersect, evaluateDataValidationCustomFormula, evaluateDataValidationNumericOperand, getDataValidationRuleForCoord, getDefaultNumericDataValidationFeedback, getOwnerCellForBorderEdge, getPreparedCellInput, intersectBounds, isFormulaInput, isValidDataValidationLiteralOperandValue, mergeCellFormats, normalizeBorderEdge, normalizeBounds, normalizeConditionalFormatRule, normalizeConditionalFormatRules, normalizeDataValidationFormulaOperandInput, normalizeDataValidationRule, normalizeDataValidationRules, normalizeSheetConditionalFormats, numericToApproxNumber, parseBorderEdgeKey, parseInput, parseNumericInputWithSeparators, parseTemporalInput, recalculate, resolveDataValidationSource, rewriteConditionalFormatConditionFormulas, rewriteDataValidationConditionFormulas, rewriteFormulaReferencesForMove, subtractConditionalFormatRange, subtractDataValidationRuleRanges, translateFormulaReferences, validateDataValidationInput, withBorderEdgeContribution } from "./workbook-kernel-shared";
import { resolveNamedRange } from "@msheet/core/named-ranges";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import {
  areRangesContainedByGrid,
  isCanonicalBorderEdgeOwnerInGrid,
  isExactDeletedRangeDataValidationSourceBroken,
} from "./workbook-document-validation";
import { getGeneratedIdOrdinal, planGeneratedIds } from "./generated-id";
import {
  applyWorkbookCellInputMutation,
  applyWorkbookCellTransferPayload,
  areWorkbookCellsEqual,
  projectWorkbookCellMutation,
} from "./cell-transfer";

function resolveDataValidationSourceInDocument(
  host: WorkbookKernelContext,
  document: SpreadsheetDocumentState,
  source: DataValidationListSource,
  worksheetId?: string | null,
): DataValidationSourceResolution {
  const settings = host.getSettings();
  return resolveDataValidationSource(source, {
    hasSheet: (sheetId) => Boolean(document.sheets[sheetId]),
    getCellData: (sheetId, row, col) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return undefined;
      const target = host.resolveSheetCoord(sheet, { row, col });
      return sheet.cells[cellKey(target.row, target.col)];
    },
    getNamedRange: (name) => resolveNamedRange(
      document.namedRanges,
      name,
      worksheetId,
    ),
    locale: settings.locale,
    dateOrderPreference: settings.dateOrderPreference,
    decimalSeparator: settings.decimalSeparator,
    thousandsSeparator: settings.thousandsSeparator,
    functionLanguage: settings.functionLanguage,
  });
}

function createTransferredCell(
  host: WorkbookKernelContext,
  write: Extract<CellWrite, { kind: "transfer" }>,
): CellData {
  const requestedInput = write.input ?? write.payload.input;
  const baseCell: CellData = write.materialization
    ? {
        input: write.materialization.source?.kind === "text"
          && isFormulaInput(requestedInput)
          ? `'${requestedInput}`
          : requestedInput,
        value: clonePivotCellValue(write.materialization.value),
        ...(write.materialization.source
          ? { source: { ...write.materialization.source } }
          : {}),
      }
    : host.parseCellInput(requestedInput, {
        formulaMode: write.formulaMode,
      });

  return applyWorkbookCellTransferPayload(baseCell, write.payload, {
    input: baseCell.input,
  });
}

interface RangeStoreClearPlan {
  clearConditionalFormats: boolean;
  clearDataValidation: boolean;
  ranges: readonly SelectionRange[];
  sheetId: string;
}

function assertValidBorderEdgePatches(
  host: WorkbookKernelContext,
  entries: readonly SheetBorderEdgePatch[],
  gridOverrides: ReadonlyMap<string, { rows: number; cols: number }> = new Map(),
): void {
  const mergedPatches = new Map<string, SheetBorderEdgePatch>();
  for (const patch of entries) {
    mergedPatches.set(`${patch.sheetId}:${patch.key}:${patch.owner ?? "both"}`, patch);
    const sheet = host.state.sheets[patch.sheetId];
    if (!sheet) throw new TypeError(`Worksheet "${patch.sheetId}" does not exist.`);
    const grid = {
      rows: gridOverrides.get(patch.sheetId)?.rows
        ?? sheet.gridRows
        ?? host.state.config.rows,
      cols: gridOverrides.get(patch.sheetId)?.cols
        ?? sheet.gridCols
        ?? host.state.config.cols,
    };
    const owners: BorderEdgeOwner[] = patch.owner
      ? [patch.owner]
      : ["start", "end"];
    const validOwnerCount = owners.filter((owner) => (
      isCanonicalBorderEdgeOwnerInGrid(patch.key, owner, grid)
    )).length;
    if (
      patch.style
      && (patch.owner ? validOwnerCount !== 1 : validOwnerCount === 0)
    ) {
      throw new TypeError(`Border patch "${patch.key}" has an invalid owner.`);
    }
    if (
      patch.order !== undefined
      && (
        !Number.isSafeInteger(patch.order)
        || patch.order < 0
        || patch.order >= Number.MAX_SAFE_INTEGER
      )
    ) {
      throw new TypeError(`Border patch "${patch.key}" has an invalid write order.`);
    }
  }

  const generatedOrderCount = [...mergedPatches.values()].reduce((count, patch) => {
    if (!patch.style || patch.order !== undefined) return count;
    const sheet = host.state.sheets[patch.sheetId]!;
    const grid = gridOverrides.get(patch.sheetId) ?? {
      rows: sheet.gridRows ?? host.state.config.rows,
      cols: sheet.gridCols ?? host.state.config.cols,
    };
    const owners: BorderEdgeOwner[] = patch.owner
      ? [patch.owner]
      : ["start", "end"];
    return count + owners.filter((owner) => (
      isCanonicalBorderEdgeOwnerInGrid(patch.key, owner, grid)
    )).length;
  }, 0);
  if (
    !Number.isSafeInteger(host.nextBorderWriteOrder)
    || host.nextBorderWriteOrder < 0
    || generatedOrderCount > Number.MAX_SAFE_INTEGER - host.nextBorderWriteOrder
  ) {
    throw new RangeError("Border write-order space is exhausted.");
  }
}

function planCellWriteGridExpansions(
  host: WorkbookKernelContext,
  entries: readonly Pick<CellWriteBase, "sheetId" | "row" | "col">[],
  requestedExpansion?: PlannedGridExpansion,
): PlannedGridExpansion[] {
  const plannedBySheet = new Map<string, PlannedGridExpansion>();
  if (requestedExpansion) {
    const sheet = host.state.sheets[requestedExpansion.sheetId];
    if (!sheet) {
      throw new TypeError(`Worksheet "${requestedExpansion.sheetId}" does not exist.`);
    }
    const current = host.getSheetGridSize(requestedExpansion.sheetId);
    plannedBySheet.set(requestedExpansion.sheetId, {
      sheetId: requestedExpansion.sheetId,
      rows: Math.max(current.rows, requestedExpansion.rows),
      cols: Math.max(current.cols, requestedExpansion.cols),
    });
  }
  for (const entry of entries) {
    const sheet = host.state.sheets[entry.sheetId];
    if (!sheet) throw new TypeError(`Worksheet "${entry.sheetId}" does not exist.`);
    if (
      !Number.isSafeInteger(entry.row)
      || !Number.isSafeInteger(entry.col)
      || entry.row < 0
      || entry.col < 0
      || entry.row >= Number.MAX_SAFE_INTEGER
      || entry.col >= Number.MAX_SAFE_INTEGER
    ) {
      throw new TypeError(
        `Cell write coordinate (${entry.row}, ${entry.col}) is invalid for worksheet "${entry.sheetId}".`,
      );
    }
    const current = plannedBySheet.get(entry.sheetId) ?? (() => {
      const grid = host.getSheetGridSize(entry.sheetId);
      return { sheetId: entry.sheetId, rows: grid.rows, cols: grid.cols };
    })();
    current.rows = Math.max(current.rows, entry.row + 1);
    current.cols = Math.max(current.cols, entry.col + 1);
    plannedBySheet.set(entry.sheetId, current);
  }
  return [...plannedBySheet.values()];
}

function areRangesWithinWorksheetGrid(
  host: WorkbookKernelContext,
  sheetId: string,
  ranges: readonly SelectionRange[],
  grid: { rows: number; cols: number },
): boolean {
  const sheet = host.state.sheets[sheetId];
  return Boolean(sheet)
    && areRangesContainedByGrid(ranges, grid);
}

function areRangesWithinWorksheet(
  host: WorkbookKernelContext,
  sheetId: string,
  ranges: readonly SelectionRange[],
): boolean {
  return areRangesWithinWorksheetGrid(
    host,
    sheetId,
    ranges,
    host.getSheetGridSize(sheetId),
  );
}

function isDataValidationRuleRangeValid(
  host: WorkbookKernelContext,
  sheetId: string,
  rule: {
    condition: DataValidationRule["condition"];
    ranges: readonly SelectionRange[];
  },
  gridOverrides: ReadonlyMap<string, { rows: number; cols: number }> = new Map(),
): boolean {
  if (!areRangesWithinWorksheetGrid(
    host,
    sheetId,
    rule.ranges,
    gridOverrides.get(sheetId) ?? host.getSheetGridSize(sheetId),
  )) {
    return false;
  }
  const formulaAnchor = rule.condition.kind === "customFormula"
    || rule.condition.kind === "number"
    ? rule.condition.formulaAnchor
    : undefined;
  if (
    formulaAnchor
    && !areRangesContainedByGrid(
      [{ start: formulaAnchor, end: formulaAnchor }],
      gridOverrides.get(sheetId) ?? host.getSheetGridSize(sheetId),
    )
  ) {
    return false;
  }
  if (
    rule.condition.kind !== "list"
    || rule.condition.source.kind !== "range"
  ) {
    return true;
  }
  const source = rule.condition.source;
  if (source.broken !== undefined) {
    return isExactDeletedRangeDataValidationSourceBroken(source.broken);
  }
  if (!host.state.sheets[source.sheetId]) return false;
  return areRangesWithinWorksheetGrid(
    host,
    source.sheetId,
    [source.range],
    gridOverrides.get(source.sheetId) ?? host.getSheetGridSize(source.sheetId),
  );
}

function isValidConditionalFormatId(
  id: string,
): boolean {
  try {
    getGeneratedIdOrdinal(id, "cf-");
    return true;
  } catch {
    return false;
  }
}

function publishDataValidationRule(
  host: WorkbookKernelContext,
  sheetId: string,
  rule: DataValidationRule,
): string {
  const previousCounter = host.dataValidationCounter;
  const reservation = planGeneratedIds(
    previousCounter,
    1,
    "dv-",
    "Data-validation",
  );
  const publishedRule = { ...rule, id: reservation.ids[0]! };
  host.dataValidationCounter = reservation.nextCounter;
  host.updateDocument((document) => {
    const sheet = document.sheets[sheetId];
    if (!sheet) return;
    const existing = sheet.dataValidationRules ?? [];
    sheet.dataValidationRules = [
      ...existing.flatMap((candidate) => {
        const remaining = subtractDataValidationRuleRanges(
          candidate,
          publishedRule.ranges,
        );
        return remaining ? [remaining] : [];
      }),
      publishedRule,
    ];
  }, { recalc: false, reapplyFilters: false });
  return publishedRule.id;
}

interface PlannedGridExpansion {
  cols: number;
  rows: number;
  sheetId: string;
}

function getRangeFillPlannedGrid(
  host: WorkbookKernelContext,
  sheetId: string,
  entries: readonly CellWrite[],
  metadataPlan: WorkbookRangeFillMetadataPlan,
): PlannedGridExpansion | null {
  if (!host.state.sheets[sheetId]) return null;
  const coords: CellCoord[] = [];
  for (const write of entries) {
    if (write.sheetId !== sheetId) return null;
    coords.push({ row: write.row, col: write.col });
  }
  coords.push(...metadataPlan.targetCoords);

  const ranges = [
    ...metadataPlan.targetRanges,
    ...metadataPlan.conditionalFormats.flatMap((rule) => rule.ranges),
    ...metadataPlan.dataValidationRules.flatMap((rule) => rule.ranges),
  ];
  if (!areRangesContainedByGrid(ranges, {
    rows: Number.MAX_SAFE_INTEGER,
    cols: Number.MAX_SAFE_INTEGER,
  })) return null;
  for (const range of ranges) {
    const bounds = normalizeBounds(range);
    coords.push(bounds.topLeft, bounds.bottomRight);
  }

  for (const patch of metadataPlan.borderPatches) {
    if (!patch.style) continue;
    const edge = parseBorderEdgeKey(patch.key);
    if (!edge) continue;
    const owners: BorderEdgeOwner[] = patch.owner
      ? [patch.owner]
      : ["start", "end"];
    for (const owner of owners) {
      const coord = getOwnerCellForBorderEdge(edge, owner);
      if (
        coord
        && Number.isSafeInteger(coord.row)
        && Number.isSafeInteger(coord.col)
        && coord.row >= 0
        && coord.col >= 0
      ) coords.push(coord);
    }
  }

  if (coords.some((coord) => (
    !Number.isSafeInteger(coord.row)
    || !Number.isSafeInteger(coord.col)
    || coord.row < 0
    || coord.col < 0
    || coord.row >= Number.MAX_SAFE_INTEGER
    || coord.col >= Number.MAX_SAFE_INTEGER
  ))) return null;

  const current = host.getSheetGridSize(sheetId);
  return {
    sheetId,
    rows: Math.max(current.rows, ...coords.map((coord) => coord.row + 1)),
    cols: Math.max(current.cols, ...coords.map((coord) => coord.col + 1)),
  };
}

function rejectPartialSpillCellClears(
  sheetId: string,
  sheet: Worksheet | undefined,
  targets: readonly CellCoord[],
): CellWriteResult | null {
  if (!sheet) return null;

  const targetKeys = new Set(targets.map((target) => cellKey(target.row, target.col)));
  for (const target of targets) {
    const cell = sheet.cells[cellKey(target.row, target.col)];
    if (cell?.spill?.kind !== "child") continue;

    const anchor = { ...cell.spill.anchor };
    const anchorCell = sheet.cells[cellKey(anchor.row, anchor.col)];
    const anchorSpill = anchorCell?.spill?.kind === "anchor"
      ? anchorCell.spill
      : null;
    const range = {
      start: { ...anchor },
      end: anchorSpill
        ? {
            row: anchor.row + anchorSpill.height - 1,
            col: anchor.col + anchorSpill.width - 1,
          }
        : { ...anchor },
    };
    const coversFullFootprint = Boolean(anchorSpill) && (() => {
      for (let row = range.start.row; row <= range.end.row; row += 1) {
        for (let col = range.start.col; col <= range.end.col; col += 1) {
          if (!targetKeys.has(cellKey(row, col))) return false;
        }
      }
      return true;
    })();
    if (coversFullFootprint) continue;

    return {
      ok: false,
      error: {
        code: "spillChildDestination",
        message: "Spill result cells cannot be cleared independently from their anchor.",
        sheetId,
        coord: { ...target },
        anchor,
        range,
      },
    };
  }
  return null;
}

export const cellsMethods = {
  getDataValidationRules(this: WorkbookKernelContext, sheetId: string): DataValidationRule[] {
    const rules = this.state.sheets[sheetId]?.dataValidationRules;
    return (normalizeDataValidationRules(rules) ?? []).map((rule) => (
      this.getDataValidationRuleReadModel(rule)
    ));
  },

  getDataValidationRule(this: WorkbookKernelContext, sheetId: string, coord: CellCoord): DataValidationRule | null {
    const rule = getDataValidationRuleForCoord(
      this.state.sheets[sheetId]?.dataValidationRules,
      coord,
    );
    if (!rule) return null;
    const normalized = normalizeDataValidationRule(rule, rule.id);
    return normalized ? this.getDataValidationRuleReadModel(normalized) : null;
  },

  getDataValidationRuleReadModel(this: WorkbookKernelContext, rule: DataValidationRule): DataValidationRule {
    if (rule.condition.kind !== "list") return rule;
    if (rule.condition.source.kind !== "literal") return rule;
    // Keep the pre-M3.2 literal condition shape enumerable for consumers that
    // compare legacy read models, while exposing source for new callers.
    Object.defineProperty(rule.condition, "source", {
      configurable: true,
      enumerable: false,
      value: rule.condition.source,
      writable: true,
    });
    return rule;
  },

  getDataValidationResult(this: WorkbookKernelContext, sheetId: string, coord: CellCoord, input: string, candidate?: CellData, validationDocument?: SpreadsheetDocumentState, validationNow = new Date()): DataValidationCheckResult {
    const target = this.resolveSheetCoord(this.state.sheets[sheetId], coord);
    const rule = getDataValidationRuleForCoord(
      this.state.sheets[sheetId]?.dataValidationRules,
      target,
    );
    const settings = this.getSettings();
    const usesFormulaValidation = rule?.condition.kind === "number"
      || rule?.condition.kind === "customFormula";
    let validationCandidate = usesFormulaValidation
      ? candidate ?? this.parseCellInput(input)
      : undefined;
    let operandDocument = validationDocument;
    if (
      usesFormulaValidation
      && !validationDocument
      && (
        rule?.condition.kind === "customFormula"
        || validationCandidate?.source?.kind === "formula"
        || (
          rule?.condition.kind === "number"
          && this.hasDataValidationFormulaOperand(rule.condition)
        )
      )
    ) {
      operandDocument = this.createDataValidationPreviewDocument(
        sheetId,
        target,
        validationCandidate!,
        validationNow,
      );
      validationCandidate = operandDocument.sheets[sheetId]?.cells[cellKey(target.row, target.col)]
        ?? validationCandidate;
    }
    const validationRule = operandDocument
      ? getDataValidationRuleForCoord(
          operandDocument.sheets[sheetId]?.dataValidationRules,
          target,
        ) ?? rule
      : rule;
    const formulaAnchor = validationRule?.condition.kind === "number"
      ? validationRule.condition.formulaAnchor ?? normalizeBounds(validationRule.ranges[0]!).topLeft
      : validationRule?.condition.kind === "customFormula"
        ? validationRule.condition.formulaAnchor
        : target;
    const customValidationFormula = validationRule?.condition.kind === "customFormula"
      ? validationRule.condition.formula
      : null;
    const listSourceResolution = validationRule?.condition.kind === "list"
      ? operandDocument
        ? resolveDataValidationSourceInDocument(
            this,
            operandDocument,
            validationRule.condition.source,
            sheetId,
          )
        : this.resolveDataValidationSource(validationRule.condition.source, sheetId)
      : undefined;
    return validateDataValidationInput(
      validationRule,
      input,
      listSourceResolution,
      {
        candidate: validationCandidate,
        ...(validationRule?.condition.kind === "number" && operandDocument
          ? {
              resolveNumericOperand: (operand: DataValidationOperand) => (
                operand.kind === "literal"
                  ? operand.value
                  : evaluateDataValidationNumericOperand(operand, {
                      document: operandDocument,
                      sheetId,
                      coord: target,
                      anchor: formulaAnchor,
                      numeric: this.numericBackend,
                      locale: settings.locale,
                      dateOrderPreference: settings.dateOrderPreference,
                      decimalSeparator: settings.decimalSeparator,
                      thousandsSeparator: settings.thousandsSeparator,
                      functionRegistry: this.formulaFunctionRegistry,
                      now: validationNow,
                      workbookName: this.workbookName,
                    })
              ),
            }
          : {}),
        ...(customValidationFormula && operandDocument
          ? {
              resolveCustomFormula: () => evaluateDataValidationCustomFormula(
                customValidationFormula,
                {
                  document: operandDocument,
                  sheetId,
                  coord: target,
                  anchor: formulaAnchor,
                  numeric: this.numericBackend,
                  locale: settings.locale,
                  dateOrderPreference: settings.dateOrderPreference,
                  decimalSeparator: settings.decimalSeparator,
                  thousandsSeparator: settings.thousandsSeparator,
                  functionRegistry: this.formulaFunctionRegistry,
                  now: validationNow,
                  workbookName: this.workbookName,
                },
              ),
            }
          : {}),
        locale: settings.locale,
        decimalSeparator: settings.decimalSeparator,
        thousandsSeparator: settings.thousandsSeparator,
      },
    );
  },

  resolveDataValidationSource(this: WorkbookKernelContext, source: DataValidationListSource, worksheetId?: string | null): DataValidationSourceResolution {
    const settings = this.getSettings();
    return resolveDataValidationSource(source, {
      hasSheet: (sourceSheetId) => Boolean(this.state.sheets[sourceSheetId]),
      getCellData: (sourceSheetId, row, col) => (
        this.getCellData(sourceSheetId, row, col)
      ),
      getNamedRange: (name) => this.getNamedRange(name, worksheetId),
      locale: settings.locale,
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      thousandsSeparator: settings.thousandsSeparator,
      functionLanguage: settings.functionLanguage,
    });
  },

  addListDataValidationRule(this: WorkbookKernelContext, sheetId: string, input: DataValidationListRuleInput): string | null {
    if (!areRangesWithinWorksheet(this, sheetId, input.ranges)) return null;
    const source = input.source ?? {
      kind: "literal" as const,
      values: [...(input.values ?? [])],
    };
    if (!isDataValidationRuleRangeValid(this, sheetId, {
      ranges: input.ranges,
      condition: { kind: "list", source },
    })) return null;
    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: { kind: "list", source },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    } satisfies DataValidationRuleInput, "dv-1");
    if (!rule || !isDataValidationRuleRangeValid(this, sheetId, rule)) return null;
    return publishDataValidationRule(this, sheetId, rule);
  },

  addBooleanDataValidationRule(this: WorkbookKernelContext, sheetId: string, input: DataValidationBooleanRuleInput): string | null {
    if (!areRangesWithinWorksheet(this, sheetId, input.ranges)) return null;
    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: { kind: "boolean" },
      presentation: input.presentation ?? { kind: "checkbox" },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    }, "dv-1");
    if (!rule || !isDataValidationRuleRangeValid(this, sheetId, rule)) return null;
    return publishDataValidationRule(this, sheetId, rule);
  },

  addNumericDataValidationRule(this: WorkbookKernelContext, sheetId: string, input: DataValidationNumericRuleInput): string | null {
    if (!areRangesWithinWorksheet(this, sheetId, input.ranges)) return null;
    const operand = this.parseDataValidationNumericOperand(input.operand, input.mode);
    const needsSecondOperand = input.operator === "between" || input.operator === "notBetween";
    const operand2 = needsSecondOperand
      ? this.parseDataValidationNumericOperand(input.operand2, input.mode)
      : null;
    if (operand === null || (needsSecondOperand && operand2 === null)) return null;

    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: {
        kind: "number",
        mode: input.mode,
        operator: input.operator,
        operand,
        ...(needsSecondOperand ? { operand2: operand2! } : {}),
        ...(input.formulaAnchor ? { formulaAnchor: input.formulaAnchor } : {}),
      },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    }, "dv-1");
    if (!rule || !isDataValidationRuleRangeValid(this, sheetId, rule)) return null;
    return publishDataValidationRule(this, sheetId, rule);
  },

  addCustomFormulaDataValidationRule(this: WorkbookKernelContext, sheetId: string, input: DataValidationCustomFormulaRuleInput): string | null {
    if (!areRangesWithinWorksheet(this, sheetId, input.ranges)) return null;
    const parsedFormula = this.parseDataValidationFormulaOperand(
      input.formula,
      input.formulaAnchor ? "canonical" : "user",
    );
    if (!parsedFormula || parsedFormula.kind !== "formula") return null;
    const rule = normalizeDataValidationRule({
      ranges: input.ranges,
      condition: {
        kind: "customFormula",
        formula: parsedFormula.formula,
        ...(input.formulaAnchor ? { formulaAnchor: input.formulaAnchor } : {}),
      },
      invalidBehavior: input.invalidBehavior,
      allowBlank: input.allowBlank,
      inputMessage: input.inputMessage,
      errorMessage: input.errorMessage,
    }, "dv-1");
    if (!rule || !isDataValidationRuleRangeValid(this, sheetId, rule)) return null;
    return publishDataValidationRule(this, sheetId, rule);
  },

  parseDataValidationNumericOperand(this: WorkbookKernelContext, input: DataValidationOperand | number | string | undefined, mode: DataValidationNumericMode = "decimal"): DataValidationOperand | null {
    if (typeof input === "object" && input !== null) {
      if (input.kind === "literal") {
        return isValidDataValidationLiteralOperandValue(input.value, mode)
          ? { kind: "literal", value: input.value }
          : null;
      }
      if (input.kind === "formula") {
        return this.parseDataValidationFormulaOperand(input.formula, "canonical");
      }
      return null;
    }
    if (typeof input === "number") {
      return isValidDataValidationLiteralOperandValue(input, mode)
        ? { kind: "literal", value: input }
        : null;
    }
    if (typeof input !== "string") return null;
    if (isFormulaInput(input)) return this.parseDataValidationFormulaOperand(input);
    if (mode === "textLength") {
      const trimmed = input.trim();
      if (!/^[+-]?\d+$/.test(trimmed)) return null;
      const value = Number(trimmed);
      return isValidDataValidationLiteralOperandValue(value, mode)
        ? { kind: "literal", value }
        : null;
    }
    if (mode === "date" || mode === "time") {
      const temporal = parseTemporalInput(input, this.locale, this.dateOrderPreference);
      if (
        temporal?.kind === mode
        && isValidDataValidationLiteralOperandValue(temporal.serialNumber, mode)
      ) {
        return { kind: "literal", value: temporal.serialNumber };
      }
    }
    const parsed = parseNumericInputWithSeparators(input, {
      locale: this.locale,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
    });
    if (parsed === null) return null;
    const value = numericToApproxNumber(parsed);
    return isValidDataValidationLiteralOperandValue(value, mode)
      ? { kind: "literal", value }
      : null;
  },

  parseDataValidationFormulaOperand(this: WorkbookKernelContext, input: string, formulaMode: "user" | "canonical" = "user"): DataValidationOperand | null {
    const canonical = this.parseCellInput(input, { formulaMode }).input;
    const formula = normalizeDataValidationFormulaOperandInput(
      canonical,
      this.formulaFunctionRegistry,
    );
    return formula ? { kind: "formula", formula } : null;
  },

  clearDataValidationRules(this: WorkbookKernelContext, sheetId: string, ranges: readonly SelectionRange[]): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet?.dataValidationRules || ranges.length === 0) return false;
    const next = sheet.dataValidationRules.flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, ranges);
      return remaining ? [remaining] : [];
    });
    const changed = next.length !== sheet.dataValidationRules.length
      || next.some((rule, index) => (
        JSON.stringify(rule) !== JSON.stringify(sheet.dataValidationRules?.[index])
      ));
    if (!changed) return false;

    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      target.dataValidationRules = next.length > 0 ? next : undefined;
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  replaceDataValidationRules(this: WorkbookKernelContext, sheetId: string, targetRanges: readonly SelectionRange[], rules: readonly DataValidationRule[]): boolean {
    const sheet = this.state.sheets[sheetId];
    if (
      !sheet
      || targetRanges.length === 0
      || !areRangesWithinWorksheet(this, sheetId, targetRanges)
      || rules.some((rule) => !isDataValidationRuleRangeValid(this, sheetId, rule))
    ) return false;

    const normalizedTemplates = rules.flatMap((rule) => {
      const normalized = normalizeDataValidationRule(
        { ...rule, id: "" },
        "dv-1",
      );
      return normalized ? [normalized] : [];
    });
    const previousCounter = this.dataValidationCounter;
    const reservation = planGeneratedIds(
      previousCounter,
      normalizedTemplates.length,
      "dv-",
      "Data-validation",
    );
    const normalizedRules = normalizedTemplates.map((rule, index) => ({
      ...rule,
      id: reservation.ids[index]!,
    }));
    let next = (sheet.dataValidationRules ?? []).flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, targetRanges);
      return remaining ? [remaining] : [];
    });
    for (const rule of normalizedRules) {
      next = [
        ...next.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, rule.ranges);
          return remaining ? [remaining] : [];
        }),
        rule,
      ];
    }

    const current = sheet.dataValidationRules ?? [];
    const changed = JSON.stringify(next) !== JSON.stringify(current);
    if (!changed) return false;

    this.dataValidationCounter = reservation.nextCounter;
    this.updateDocument((document) => {
      const target = document.sheets[sheetId];
      if (!target) return;
      target.dataValidationRules = next.length > 0 ? next : undefined;
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  replaceDataValidationRangeBundle(this: WorkbookKernelContext, input: {
    source?: { sheetId: string; ranges: readonly SelectionRange[] };
    target: {
      sheetId: string;
      ranges: readonly SelectionRange[];
      rules: readonly DataValidationRule[];
    };
  }): boolean {
    const targetSheet = this.state.sheets[input.target.sheetId];
    if (!targetSheet || input.target.ranges.length === 0) return false;
    const sourceSheet = input.source
      ? this.state.sheets[input.source.sheetId]
      : undefined;
    if (input.source && !sourceSheet) return false;

    const sourceRanges = input.source?.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })) ?? [];
    const targetRanges = input.target.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
    if (
      (input.source && !areRangesWithinWorksheet(
        this,
        input.source.sheetId,
        sourceRanges,
      ))
      || !areRangesContainedByGrid(targetRanges, {
        rows: Number.MAX_SAFE_INTEGER,
        cols: Number.MAX_SAFE_INTEGER,
      })
    ) return false;

    const targetBounds = targetRanges.map((range) => normalizeBounds(range));
    const targetRows = Math.max(
      ...targetBounds.map((bounds) => bounds.bottomRight.row),
    ) + 1;
    const targetCols = Math.max(
      ...targetBounds.map((bounds) => bounds.bottomRight.col),
    ) + 1;
    const currentTargetGrid = this.getSheetGridSize(input.target.sheetId);
    const plannedTargetGrid = {
      rows: Math.max(currentTargetGrid.rows, targetRows),
      cols: Math.max(currentTargetGrid.cols, targetCols),
    };
    const gridOverrides = new Map([[input.target.sheetId, plannedTargetGrid]]);
    if (input.target.rules.some((rule) => !isDataValidationRuleRangeValid(
      this,
      input.target.sheetId,
      rule,
      gridOverrides,
    ))) return false;

    const previousCounter = this.dataValidationCounter;
    const normalizedTemplates = input.target.rules.flatMap((rule) => {
      const normalized = normalizeDataValidationRule(
        { ...rule, id: "" },
        "dv-1",
      );
      return normalized ? [normalized] : [];
    });
    const reservation = planGeneratedIds(
      previousCounter,
      normalizedTemplates.length,
      "dv-",
      "Data-validation",
    );
    const normalizedRules = normalizedTemplates.map((rule, index) => ({
      ...rule,
      id: reservation.ids[index]!,
    }));

    const nextBySheet = new Map<string, DataValidationRule[]>();
    const getNextRules = (sheetId: string): DataValidationRule[] => {
      const pending = nextBySheet.get(sheetId);
      if (pending) return pending;
      const current = this.state.sheets[sheetId]?.dataValidationRules ?? [];
      const next = normalizeDataValidationRules(current) ?? [];
      nextBySheet.set(sheetId, next);
      return next;
    };
    const subtractRanges = (
      rules: readonly DataValidationRule[],
      ranges: readonly SelectionRange[],
    ): DataValidationRule[] => rules.flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, ranges);
      return remaining ? [remaining] : [];
    });

    if (input.source && sourceRanges.length > 0) {
      nextBySheet.set(
        input.source.sheetId,
        subtractRanges(getNextRules(input.source.sheetId), sourceRanges),
      );
    }
    let nextTarget = subtractRanges(
      getNextRules(input.target.sheetId),
      targetRanges,
    );
    for (const rule of normalizedRules) {
      nextTarget = [
        ...subtractRanges(nextTarget, rule.ranges),
        rule,
      ];
    }
    nextBySheet.set(input.target.sheetId, nextTarget);

    const needsGridExpansion = targetRows > currentTargetGrid.rows
      || targetCols > currentTargetGrid.cols;
    const changed = needsGridExpansion || [...nextBySheet].some(([sheetId, next]) => (
      JSON.stringify(next)
      !== JSON.stringify(this.state.sheets[sheetId]?.dataValidationRules ?? [])
    ));
    if (!changed) {
      return false;
    }

    this.dataValidationCounter = reservation.nextCounter;
    this.updateDocument((document) => {
      for (const [sheetId, next] of nextBySheet) {
        const sheet = document.sheets[sheetId];
        if (!sheet) continue;
        sheet.dataValidationRules = next.length > 0 ? next : undefined;
      }
      this.expandSheetGridSizeInDocument(
        document,
        input.target.sheetId,
        targetRows,
        targetCols,
      );
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  rewriteDataValidationFormulaReferencesForMove(this: WorkbookKernelContext, input: {
    sourceSheetName: string;
    targetSheetName: string;
    sourceStart: CellCoord;
    sourceEnd: CellCoord;
    targetStart: CellCoord;
    skipSheetId?: string;
    skipRanges?: readonly SelectionRange[];
  }): boolean {
    let changed = false;
    this.updateDocument((document) => {
      for (const [sheetId, sheet] of Object.entries(document.sheets)) {
        const skipBounds = sheetId === input.skipSheetId
          ? (input.skipRanges ?? []).map(normalizeBounds)
          : [];
        for (const rule of sheet.dataValidationRules ?? []) {
          if (skipBounds.length > 0 && rule.ranges.some((range) => {
            const bounds = normalizeBounds(range);
            return skipBounds.some((skip) => doBoundsIntersect(bounds, skip));
          })) {
            continue;
          }

          const condition = rewriteDataValidationConditionFormulas(
            rule.condition,
            (formula) => rewriteFormulaReferencesForMove(formula, {
              sourceSheetName: input.sourceSheetName,
              targetSheetName: input.targetSheetName,
              referenceHostSheetName: sheet.name,
              outputHostSheetName: sheet.name,
              sourceStart: input.sourceStart,
              sourceEnd: input.sourceEnd,
              targetStart: input.targetStart,
            }),
          );
          if (condition === rule.condition) continue;
          rule.condition = condition;
          changed = true;
        }
      }
    }, { recalc: false, reapplyFilters: false });
    return changed;
  },

  rewriteConditionalFormatFormulaReferencesForMove(this: WorkbookKernelContext, input: {
    sourceSheetName: string;
    targetSheetName: string;
    sourceStart: CellCoord;
    sourceEnd: CellCoord;
    targetStart: CellCoord;
    skipSheetId?: string;
    skipRanges?: readonly SelectionRange[];
  }): boolean {
    let changed = false;
    this.updateDocument((document) => {
      for (const [sheetId, sheet] of Object.entries(document.sheets)) {
        const skipBounds = sheetId === input.skipSheetId
          ? (input.skipRanges ?? []).map(normalizeBounds)
          : [];
        for (const rule of sheet.conditionalFormats ?? []) {
          if (skipBounds.length > 0 && rule.ranges.some((range) => {
            const bounds = normalizeBounds(range);
            return skipBounds.some((skip) => doBoundsIntersect(bounds, skip));
          })) {
            continue;
          }

          let conditionChanged = false;
          const condition = rewriteConditionalFormatConditionFormulas(
            rule.condition,
            (formula) => {
              const rewritten = rewriteFormulaReferencesForMove(formula, {
                sourceSheetName: input.sourceSheetName,
                targetSheetName: input.targetSheetName,
                referenceHostSheetName: sheet.name,
                outputHostSheetName: sheet.name,
                sourceStart: input.sourceStart,
                sourceEnd: input.sourceEnd,
                targetStart: input.targetStart,
              });
              if (rewritten !== formula) conditionChanged = true;
              return rewritten;
            },
          );
          if (!conditionChanged) continue;
          rule.condition = condition;
          changed = true;
        }
      }
    }, { recalc: false, reapplyFilters: false });
    return changed;
  },

  setCellInput(this: WorkbookKernelContext, sheetId: string, row: number, col: number, input: string): CellWriteResult {
    const plannedGridExpansions = planCellWriteGridExpansions(
      this,
      [{ sheetId, row, col }],
    );
    const sheet = this.state.sheets[sheetId];
    const target = this.resolveSheetCoord(sheet, { row, col });
    const rejection = this.rejectProtectedPivotCellWrites([{
      sheetId,
      row: target.row,
      col: target.col,
    }]);
    if (rejection) return rejection;
    const validation = this.getDataValidationResult(sheetId, target, input);
    if (!validation.valid && validation.behavior === "reject") {
      return {
        ok: false,
        error: this.createDataValidationError(sheetId, target, validation),
      };
    }

    const warning = !validation.valid && validation.behavior === "warn"
      ? this.createDataValidationWarning(sheetId, target, validation)
      : undefined;
    const dirtyFormulaRoots: string[] = [];
    this.updateDocument((document) => {
      for (const expansion of plannedGridExpansions) {
        this.expandSheetGridSizeInDocument(
          document,
          expansion.sheetId,
          expansion.rows,
          expansion.cols,
        );
      }
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const target = this.resolveSheetCoord(sheet, { row, col });
      const key = cellKey(target.row, target.col);
      dirtyFormulaRoots.push(`${sheetId}!${key}`);
      if (input === "") {
        delete sheet.cells[key];
        this.syncFormulaPlanCell(document, sheetId, key);
        this.syncTableHeaderForCellEdit(document, sheetId, target);
        this.syncTableCalculatedColumnsForCellEdits(document, [{
          sheetId,
          coord: target,
          kind: "nonFormula",
        }]);
        return;
      }

      const cell: CellData = sheet.cells[key]
        ? { ...sheet.cells[key] }
        : { input: "", value: null };
      delete cell.spill;
      cell.input = input;
      parseInput(
        cell,
        this.numericBackend,
        this.locale,
        this.dateOrderPreference,
        this.decimalSeparator,
        this.thousandsSeparator,
        this.functionLanguage,
        undefined,
        this.formulaFunctionRegistry,
      );
      sheet.cells[key] = cell;
      const editKind = isFormulaInput(cell.input) ? "formula" : "nonFormula";
      this.syncFormulaPlanCell(document, sheetId, key);
      const autoExpandedTableIds = this.syncTableAutoExpansionForCellEdits(document, [{
        sheetId,
        coord: target,
      }]);
      this.syncTableHeaderForCellEdit(document, sheetId, target);
      this.syncTableCalculatedColumnsForCellEdits(document, [{
        sheetId,
        coord: target,
        kind: editKind,
      }]);
      this.applyTableAutoExpansionFollowers(document, autoExpandedTableIds);
      if (autoExpandedTableIds.size > 0) {
        this.rebuildFormulaPlan(document);
      }
    }, { dirtyFormulaRoots });
    return warning ? { ok: true, warning } : { ok: true };
  },

  setCellHyperlink(this: WorkbookKernelContext, sheetId: string, row: number, col: number, hyperlink: CellHyperlink): boolean {
    const hostSheet = this.state.sheets[sheetId];
    if (
      !hostSheet
      || !Number.isInteger(row)
      || !Number.isInteger(col)
      || row < 0
      || col < 0
      || row >= this.state.config.rows
      || col >= this.state.config.cols
    ) return false;
    if (this.rejectProtectedPivotCellWrites([{ sheetId, row, col }])) return false;

    let normalized: CellHyperlink;
    if (hyperlink.kind === "external") {
      const target = hyperlink.target.trim();
      if (!target) return false;
      normalized = {
        ...hyperlink,
        target,
        ...(hyperlink.location?.trim() ? { location: hyperlink.location.trim() } : {}),
      };
    } else if (hyperlink.kind === "range") {
      if (!this.state.sheets[hyperlink.sheetId]) return false;
      const bounds = normalizeBounds(hyperlink.range);
      if (
        bounds.topLeft.row < 0
        || bounds.topLeft.col < 0
        || bounds.bottomRight.row >= this.state.config.rows
        || bounds.bottomRight.col >= this.state.config.cols
      ) return false;
      normalized = {
        ...hyperlink,
        range: {
          start: { ...bounds.topLeft },
          end: { ...bounds.bottomRight },
        },
      };
    } else {
      const namedRange = resolveNamedRange(this.state.namedRanges, hyperlink.name, sheetId, hyperlink.scope);
      if (!namedRange || namedRange.refersTo || namedRange.referenceError) return false;
      normalized = { ...hyperlink, name: namedRange.name };
    }

    const key = cellKey(row, col);
    const current = hostSheet.cells[key]?.hyperlink;
    if (JSON.stringify(current) === JSON.stringify(normalized)) return false;
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      const cell = sheet.cells[key]
        ? { ...sheet.cells[key]! }
        : { input: "", value: null } satisfies CellData;
      cell.hyperlink = cloneCellHyperlink(normalized);
      sheet.cells[key] = cell;
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  removeCellHyperlink(this: WorkbookKernelContext, sheetId: string, row: number, col: number): boolean {
    const sheet = this.state.sheets[sheetId];
    const key = cellKey(row, col);
    if (!sheet?.cells[key]?.hyperlink) return false;
    if (this.rejectProtectedPivotCellWrites([{ sheetId, row, col }])) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      const current = targetSheet?.cells[key];
      if (!targetSheet || !current) return;
      const next = { ...current };
      delete next.hyperlink;
      if (
        next.input === ""
        && next.value === null
        && !next.source
        && !next.format
        && !next.spill
        && !next.note
        && !next.commentThread
      ) {
        delete targetSheet.cells[key];
      } else {
        targetSheet.cells[key] = next;
      }
    }, { recalc: false, reapplyFilters: false });
    return true;
  },

  parseCellInput(this: WorkbookKernelContext, input: string, options: ParseCellInputOptions = {}): CellData {
    return createCellDataFromInput(input, {
      numericBackend: this.numericBackend,
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      functionLanguage: this.functionLanguage,
      formulaMode: options.formulaMode,
      functionRegistry: this.formulaFunctionRegistry,
      format: options.format,
    });
  },

  hasDataValidationFormulaOperand(this: WorkbookKernelContext, condition: Extract<DataValidationRule["condition"], { kind: "number" }>): boolean {
    return condition.operand.kind === "formula"
      || condition.operand2?.kind === "formula";
  },

  createDataValidationPreviewDocument(this: WorkbookKernelContext, sheetId: string, coord: CellCoord, candidate: CellData, validationNow: Date): SpreadsheetDocumentState {
    const previewSnapshot = cloneDocument(this.state);
    const preview: SpreadsheetDocumentState = {
      ...previewSnapshot,
      pivotSources: previewSnapshot.pivotSources ?? {},
      pivotTables: previewSnapshot.pivotTables ?? {},
      sheetObjects: previewSnapshot.sheetObjects ?? {},
    };
    const sheet = preview.sheets[sheetId];
    if (!sheet) return preview;
    const key = cellKey(coord.row, coord.col);
    if (candidate.input === "") {
      delete sheet.cells[key];
    } else {
      sheet.cells[key] = candidate;
    }
    if (Object.values(preview.tables).some((table) => table.sheetId === sheetId)) {
      this.syncTableCellWriteMutations(
        preview,
        [{ sheetId, coord }],
        candidate.input === "" ? [] : [{ sheetId, coord }],
        false,
      );
    }
    recalculate(preview.sheets, preview.sheetOrder, this.numericBackend, {
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: preview.namedRanges,
      tables: preview.tables,
      functionRegistry: this.formulaFunctionRegistry,
      now: validationNow,
      workbookName: this.workbookName,
    });
    return preview;
  },

  resolveValuePasteInput(this: WorkbookKernelContext, displayText: string, fallback: CellValueInputFallback | undefined): string {
    const probe = this.parseCellInput(displayText);
    if (probe.source && probe.source.kind !== "text") {
      return probe.input;
    }

    if (fallback) {
      return buildCommittedCellInput(
        {
          input: displayText,
          value: fallback.value,
          source: fallback.source,
        },
        this.locale,
        this.dateOrderPreference,
        this.decimalSeparator,
        this.functionLanguage,
        this.formulaFunctionRegistry,
      );
    }

    return displayText;
  },

  createDataValidationWriteCandidates(this: WorkbookKernelContext, entries: readonly CellWrite[], validationNow: Date): {
    candidates: Map<string, CellData>;
    document?: SpreadsheetDocumentState;
  } | null {
    const prospectiveValidationTargetKeys = new Set<string>();
    const prospectiveValidationTargetRules = new Map<
      string,
      Extract<DataValidationRule["condition"], {
        kind: "list" | "number" | "customFormula";
      }>
    >();
    for (const write of entries) {
      if (write.kind === "format") continue;
      const target = this.resolveSheetCoord(this.state.sheets[write.sheetId], write);
      const rule = getDataValidationRuleForCoord(
        this.state.sheets[write.sheetId]?.dataValidationRules,
        target,
      );
      if (
        rule?.condition.kind === "number"
        || rule?.condition.kind === "customFormula"
        || (
          rule?.condition.kind === "list"
          && rule.condition.source.kind === "range"
        )
      ) {
        const key = `${write.sheetId}!${cellKey(write.row, write.col)}`;
        prospectiveValidationTargetKeys.add(key);
        prospectiveValidationTargetRules.set(key, rule.condition);
      }
    }
    if (prospectiveValidationTargetKeys.size === 0) return null;

    const candidates = new Map<string, CellData>();
    for (const write of entries) {
      if (write.kind === "format") continue;
      const candidateKey = `${write.sheetId}!${cellKey(write.row, write.col)}`;
      if (!prospectiveValidationTargetKeys.has(candidateKey)) continue;
      candidates.set(candidateKey, this.createDataValidationWriteCandidate(
        write,
        this.state.sheets[write.sheetId]?.cells[cellKey(write.row, write.col)],
      ));
    }

    const needsProspectiveDocument = [...prospectiveValidationTargetKeys].some((key) => {
      const condition = prospectiveValidationTargetRules.get(key)!;
      return condition.kind === "list"
        || condition.kind === "customFormula"
        || candidates.get(key)?.source?.kind === "formula"
        || this.hasDataValidationFormulaOperand(condition);
    });
    if (!needsProspectiveDocument) return { candidates };

    for (const write of entries) {
      if (write.kind === "format") continue;
      const candidateKey = `${write.sheetId}!${cellKey(write.row, write.col)}`;
      if (prospectiveValidationTargetKeys.has(candidateKey)) continue;
      candidates.set(candidateKey, this.createDataValidationWriteCandidate(
        write,
        this.state.sheets[write.sheetId]?.cells[cellKey(write.row, write.col)],
      ));
    }

    const previewSnapshot = cloneDocument(this.state);
    const preview: SpreadsheetDocumentState = {
      ...previewSnapshot,
      pivotSources: previewSnapshot.pivotSources ?? {},
      pivotTables: previewSnapshot.pivotTables ?? {},
      sheetObjects: previewSnapshot.sheetObjects ?? {},
    };
    const headerSyncTargets: Array<{ sheetId: string; coord: CellCoord }> = [];
    const autoExpansionTargets: TableAutoExpansionCellEdit[] = [];
    for (const write of entries) {
      if (write.kind === "format") continue;
      const key = cellKey(write.row, write.col);
      const sheet = preview.sheets[write.sheetId];
      if (!sheet) continue;
      switch (write.kind) {
        case "clear-input": {
          const existing = sheet.cells[key];
          const cleared = existing
            ? projectWorkbookCellMutation("clearContent", { preserved: existing }) as CellData
            : { input: "", value: null };
          if (areWorkbookCellsEqual(cleared, { input: "", value: null })) {
            delete sheet.cells[key];
          } else {
            sheet.cells[key] = cleared;
          }
          headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
          break;
        }
        case "delete": {
          const existing = sheet.cells[key];
          const cleared = existing
            ? projectWorkbookCellMutation("clearAll", { preserved: existing }) as CellData
            : { input: "", value: null };
          if (areWorkbookCellsEqual(cleared, { input: "", value: null })) {
            delete sheet.cells[key];
          } else {
            sheet.cells[key] = cleared;
          }
          headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
          break;
        }
        case "input":
        case "literal-value":
        case "value-input":
        case "transfer":
          sheet.cells[key] = candidates.get(`${write.sheetId}!${key}`)!;
          headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
          autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
          break;
      }
    }
    this.syncTableCellWriteMutations(
      preview,
      headerSyncTargets,
      autoExpansionTargets,
      false,
    );
    recalculate(preview.sheets, preview.sheetOrder, this.numericBackend, {
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: preview.namedRanges,
      tables: preview.tables,
      functionRegistry: this.formulaFunctionRegistry,
      now: validationNow,
      workbookName: this.workbookName,
    });
    for (const write of entries) {
      if (write.kind === "format") continue;
      const key = cellKey(write.row, write.col);
      candidates.set(`${write.sheetId}!${key}`, preview.sheets[write.sheetId]?.cells[key] ?? {
        input: "",
        value: null,
      });
    }
    return { candidates, document: preview };
  },

  createDataValidationWriteCandidate(this: WorkbookKernelContext, write: Exclude<CellWrite, { kind: "format" }>, previous?: CellData): CellData {
    switch (write.kind) {
      case "input":
      {
        const parsed = this.parseCellInput(write.input, {
          format: write.format,
          formulaMode: write.formulaMode,
        });
        return write.mutation
          ? applyWorkbookCellInputMutation(parsed, previous, write.mutation)
          : applyCellContentWriteMetadata(parsed, previous, write);
      }
      case "literal-value": {
        const format = cloneCellFormat(write.format);
        const input = write.source?.kind === "text"
          && isFormulaInput(write.input)
          ? `'${write.input}`
          : write.input;
        return applyCellContentWriteMetadata({
          input,
          value: clonePivotCellValue(write.value),
          ...(write.source ? { source: { ...write.source } } : {}),
          ...(format ? { format } : {}),
        }, previous, write);
      }
      case "value-input":
        return applyCellContentWriteMetadata(this.parseCellInput(
          this.resolveValuePasteInput(write.displayText, write.fallback),
          { format: write.format },
        ), previous, write);
      case "transfer":
        return createTransferredCell(this, write);
      case "clear-input":
      case "delete":
        return { input: "", value: null };
    }
  },

  fillRange(this: WorkbookKernelContext, sheetId: string, range: SelectionRange, options: WorkbookFillOptions): WorkbookFillResult {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return { ok: true, changed: false, changedCount: 0 };
    if (this.hasMergeInRange(sheetId, normalizeBounds(range))) {
      return { ok: true, changed: false, changedCount: 0 };
    }
    const fillPlan = createWorkbookFillPlan({
      dateOrderPreference: this.dateOrderPreference,
      locale: this.locale,
      numericBackend: this.numericBackend,
      options,
      range,
      sheet,
      sheetId,
    });
    return this.writeRangeFill(
      sheetId,
      fillPlan.writes,
      fillPlan.metadataPlan,
      { recalc: fillPlan.writes.length > 0 },
    );
  },

  writeRangeFill(
    this: WorkbookKernelContext,
    sheetId: string,
    writes: Iterable<CellWrite>,
    metadataPlan: WorkbookRangeFillMetadataPlan,
    options: WriteCellsOptions = {},
  ): WorkbookFillResult {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return { ok: true, changed: false, changedCount: 0 };
    const entries = [...writes];
    const plannedGrid = getRangeFillPlannedGrid(
      this,
      sheetId,
      entries,
      metadataPlan,
    );
    if (!plannedGrid) return { ok: true, changed: false, changedCount: 0 };
    const gridOverrides = new Map([[sheetId, {
      rows: plannedGrid.rows,
      cols: plannedGrid.cols,
    }]]);
    if (
      !areRangesWithinWorksheetGrid(
        this,
        sheetId,
        metadataPlan.targetRanges,
        gridOverrides.get(sheetId)!,
      )
      || metadataPlan.dataValidationRules.some((rule) => (
        !isDataValidationRuleRangeValid(this, sheetId, rule, gridOverrides)
      ))
      || metadataPlan.conditionalFormats.some((rule) => (
        !areRangesWithinWorksheetGrid(
          this,
          sheetId,
          rule.ranges,
          gridOverrides.get(sheetId)!,
        )
        || (rule.scope && !this.isValidConditionalFormatPivotScope(sheetId, rule.scope))
      ))
    ) {
      return { ok: true, changed: false, changedCount: 0 };
    }
    assertValidBorderEdgePatches(
      this,
      metadataPlan.borderPatches.map((patch) => ({ ...patch, sheetId })),
      gridOverrides,
    );
    const protectedRegionRejection = this.rejectProtectedPivotCellWrites(
      metadataPlan.targetCoords.map((coord) => ({ sheetId, ...coord })),
    );
    if (protectedRegionRejection) {
      return { ...protectedRegionRejection, changed: false, changedCount: 0 };
    }
    const previousValidationRules = sheet.dataValidationRules;
    const previousConditionalFormats = sheet.conditionalFormats;
    const previousDataValidationCounter = this.dataValidationCounter;
    const previousConditionalFormatCounter = this.conditionalFormatCounter;

    const validationTemplates = metadataPlan.dataValidationRules.flatMap((rule) => {
      const normalized = normalizeDataValidationRule(
        { ...rule, id: "" },
        "dv-1",
      );
      return normalized ? [normalized] : [];
    });
    const validationReservation = planGeneratedIds(
      previousDataValidationCounter,
      validationTemplates.length,
      "dv-",
      "Data-validation",
    );
    let nextValidationRules = (previousValidationRules ?? []).flatMap((rule) => {
      const remaining = subtractDataValidationRuleRanges(rule, metadataPlan.targetRanges);
      return remaining ? [remaining] : [];
    });
    for (let index = 0; index < validationTemplates.length; index += 1) {
      const normalized = {
        ...validationTemplates[index]!,
        id: validationReservation.ids[index]!,
      };
      nextValidationRules = [
        ...nextValidationRules.flatMap((candidate) => {
          const remaining = subtractDataValidationRuleRanges(candidate, normalized.ranges);
          return remaining ? [remaining] : [];
        }),
        normalized,
      ];
    }

    const clearBounds = metadataPlan.targetRanges.map(normalizeBounds);
    const retainedConditionalFormats = this.normalizeConditionalFormatRules(
      previousConditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    ).flatMap((rule) => {
      if (rule.scope && rule.ranges.some((range) => (
        clearBounds.some((bounds) => intersectBounds(normalizeBounds(range), bounds) !== null)
      ))) return [];
      const ranges = rule.scope
        ? rule.ranges
        : rule.ranges.flatMap((range) => subtractConditionalFormatRange(range, clearBounds));
      if (ranges.length === 0) return [];
      const oldAnchor = normalizeBounds(rule.ranges[0]!).topLeft;
      const newAnchor = normalizeBounds(ranges[0]!).topLeft;
      return [{
        ...rule,
        ranges,
        condition: oldAnchor.row === newAnchor.row && oldAnchor.col === newAnchor.col
          ? rule.condition
          : rewriteConditionalFormatConditionFormulas(rule.condition, (formula) => (
              translateFormulaReferences(
                formula,
                newAnchor.row - oldAnchor.row,
                newAnchor.col - oldAnchor.col,
              )
            )),
      }];
    });
    const conditionalFormatTemplates = metadataPlan.conditionalFormats.flatMap((rule, priority) => {
      const normalized = this.normalizeConditionalFormatRule({
        ...rule,
        id: "cf-1",
        priority,
      }, priority, { functionRegistry: this.formulaFunctionRegistry });
      return normalized ? [normalized] : [];
    });
    const conditionalFormatReservation = planGeneratedIds(
      previousConditionalFormatCounter,
      conditionalFormatTemplates.length,
      "cf-",
      "Conditional-format",
    );
    const copiedConditionalFormats = conditionalFormatTemplates.map((rule, index) => ({
      ...rule,
      id: conditionalFormatReservation.ids[index]!,
    }));
    const nextConditionalFormats = this.normalizeConditionalFormatRules(
      [...copiedConditionalFormats, ...retainedConditionalFormats]
        .map((rule, priority) => ({ ...rule, priority })),
      { functionRegistry: this.formulaFunctionRegistry },
    );

    const ruleSemantics = <Rule extends { id: string }>(rules: readonly Rule[]) => (
      rules.map((rule) => {
        const { id: _id, ...semantics } = rule;
        return semantics;
      })
    );
    const validationChanged = JSON.stringify(ruleSemantics(nextValidationRules))
      !== JSON.stringify(ruleSemantics(previousValidationRules ?? []));
    const conditionalFormatsChanged = JSON.stringify(ruleSemantics(nextConditionalFormats))
      !== JSON.stringify(ruleSemantics(previousConditionalFormats ?? []));
    const metadataChanged = validationChanged || conditionalFormatsChanged;
    if (entries.length === 0 && metadataPlan.borderPatches.length === 0 && !metadataChanged) {
      return { ok: true, changed: false, changedCount: 0 };
    }

    this.dataValidationCounter = validationChanged
      ? validationReservation.nextCounter
      : previousDataValidationCounter;
    this.conditionalFormatCounter = conditionalFormatsChanged
      ? conditionalFormatReservation.nextCounter
      : previousConditionalFormatCounter;
    if (validationChanged) {
      sheet.dataValidationRules = nextValidationRules.length > 0
        ? nextValidationRules
        : undefined;
    }
    if (conditionalFormatsChanged) {
      sheet.conditionalFormats = nextConditionalFormats.length > 0
        ? nextConditionalFormats
        : undefined;
    }
    const result = entries.length > 0 || metadataPlan.borderPatches.length > 0
      ? this.writeCellsWithBorderEdges(
          entries,
          options,
          metadataPlan.borderPatches.map((patch) => ({ ...patch, sheetId })),
          undefined,
          plannedGrid,
        )
      : (() => {
          this.updateDocument((document) => {
            this.expandSheetGridSizeInDocument(
              document,
              plannedGrid.sheetId,
              plannedGrid.rows,
              plannedGrid.cols,
            );
          }, { recalc: false, reapplyFilters: false });
          return { ok: true } as const;
        })();
    if (!result.ok) {
      sheet.dataValidationRules = previousValidationRules;
      sheet.conditionalFormats = previousConditionalFormats;
      this.dataValidationCounter = previousDataValidationCounter;
      this.conditionalFormatCounter = previousConditionalFormatCounter;
    }
    return {
      ...result,
      changed: result.ok,
      changedCount: result.ok
        ? entries.length
          + metadataPlan.borderPatches.length
          + (validationChanged ? 1 : 0)
          + (conditionalFormatsChanged ? 1 : 0)
        : 0,
    };
  },

  writeCells(this: WorkbookKernelContext, writes: Iterable<CellWrite>, options: WriteCellsOptions = {}): CellWriteResult {
    return this.writeCellsWithBorderEdges(writes, options, []);
  },

  writeCellsWithBorderEdges(
    this: WorkbookKernelContext,
    writes: Iterable<CellWrite>,
    options: WriteCellsOptions,
    borderEdgePatches: readonly SheetBorderEdgePatch[],
    rangeStoreClearPlan?: RangeStoreClearPlan,
    plannedGridExpansion?: PlannedGridExpansion,
  ): CellWriteResult {
    const entries = [...writes];
    if (
      entries.length === 0
      && borderEdgePatches.length === 0
      && !rangeStoreClearPlan
      && !plannedGridExpansion
    ) {
      return { ok: true };
    }
    const plannedGridExpansions = planCellWriteGridExpansions(
      this,
      entries,
      plannedGridExpansion,
    );
    const gridOverrides = new Map(plannedGridExpansions.map((expansion) => [
      expansion.sheetId,
      { rows: expansion.rows, cols: expansion.cols },
    ]));
    assertValidBorderEdgePatches(this, borderEdgePatches, gridOverrides);
    const rejection = this.rejectProtectedPivotCellWrites([
      ...entries,
      ...this.getBorderEdgePatchTargets(borderEdgePatches),
    ]);
    if (rejection) return rejection;
    const warnings: DataValidationWarning[] = [];
    const hasRelevantDataValidation = !rangeStoreClearPlan && entries.some((write) => (
      (this.state.sheets[write.sheetId]?.dataValidationRules?.length ?? 0) > 0
    ));
    if (hasRelevantDataValidation) {
      const validationNow = new Date();
      const validationPreview = this.createDataValidationWriteCandidates(
        entries,
        validationNow,
      );
      for (const write of entries) {
        const input = this.getCellWriteValidationInput(write);
        if (input === null) continue;
        const target = this.resolveSheetCoord(this.state.sheets[write.sheetId], {
          row: write.row,
          col: write.col,
        });
        const validation = this.getDataValidationResult(
          write.sheetId,
          target,
          input,
          validationPreview?.candidates.get(`${write.sheetId}!${cellKey(write.row, write.col)}`),
          validationPreview?.document,
          validationNow,
        );
        if (!validation.valid && validation.behavior === "reject") {
          return {
            ok: false,
            error: this.createDataValidationError(
              write.sheetId,
              target,
              validation,
              validationPreview?.document,
            ),
          };
        }
        if (!validation.valid && validation.behavior === "warn") {
          warnings.push(this.createDataValidationWarning(
            write.sheetId,
            target,
            validation,
            validationPreview?.document,
          ));
        }
      }
    }

    const rebuildFormulaPlan = options.formulaPlan === "rebuild";
    const dirtyFormulaRoots = rebuildFormulaPlan ? null : new Set<string>();
    const dirtyPivotSourceCells = Object.keys(this.state.pivotSources).length > 0
      ? new Set<string>()
      : null;
    const mutationOptions: DocumentMutationOptions = {
      ...options,
      ...(dirtyPivotSourceCells ? { dirtyPivotSourceCells } : {}),
    };
    if (dirtyFormulaRoots) {
      mutationOptions.dirtyFormulaRoots = dirtyFormulaRoots;
    }
    const parsedInputCaches = entries.length >= MIN_BULK_CELL_WRITE_COUNT
      ? {
          canonical: new Map<string, CellData>(),
          user: new Map<string, CellData>(),
        }
      : null;
    const parseBatchCellInput = (
      input: string,
      parseOptions: ParseCellInputOptions = {},
    ): CellData => {
      if (!parsedInputCaches || parseOptions.format !== undefined) {
        return this.parseCellInput(input, parseOptions);
      }
      const cache = parseOptions.formulaMode === "canonical"
        ? parsedInputCaches.canonical
        : parsedInputCaches.user;
      const cached = cache.get(input);
      if (cached) return cloneDocumentCell(cached);

      const parsed = this.parseCellInput(input, parseOptions);
      if (cache.size < MAX_BATCH_PARSE_CACHE_SIZE) {
        cache.set(input, parsed);
      }
      return parsed;
    };

    this.updateDocument((document) => {
      for (const expansion of plannedGridExpansions) {
        this.expandSheetGridSizeInDocument(
          document,
          expansion.sheetId,
          expansion.rows,
          expansion.cols,
        );
      }
      const hasTables = Object.keys(document.tables).length > 0;
      const tableBoundsBySheet = new Map<string, RectBounds[]>();
      for (const table of Object.values(document.tables)) {
        const bounds = tableBoundsBySheet.get(table.sheetId) ?? [];
        bounds.push(normalizeBounds(table.range));
        tableBoundsBySheet.set(table.sheetId, bounds);
      }
      const headerSyncTargets: Array<{ sheetId: string; coord: CellCoord }> = [];
      const autoExpansionTargets: TableAutoExpansionCellEdit[] = [];

      for (const write of entries) {
        const sheet = document.sheets[write.sheetId];
        if (!sheet) continue;

        const key = cellKey(write.row, write.col);
        dirtyPivotSourceCells?.add(`${write.sheetId}!${key}`);
        if (dirtyFormulaRoots && write.kind !== "format") {
          dirtyFormulaRoots.add(`${write.sheetId}!${key}`);
        }

        switch (write.kind) {
          case "input": {
            const previous = sheet.cells[key];
            const parsed = parseBatchCellInput(write.input, {
              format: write.format,
              formulaMode: write.formulaMode,
            });
            sheet.cells[key] = write.mutation
              ? applyWorkbookCellInputMutation(parsed, previous, write.mutation)
              : applyCellContentWriteMetadata(parsed, previous, write);
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "literal-value": {
            const previous = sheet.cells[key];
            const format = cloneCellFormat(write.format);
            const input = write.source?.kind === "text"
              && isFormulaInput(write.input)
              ? `'${write.input}`
              : write.input;
            sheet.cells[key] = applyCellContentWriteMetadata(
              {
                input,
                value: clonePivotCellValue(write.value),
                ...(write.source ? { source: { ...write.source } } : {}),
                ...(format ? { format } : {}),
              },
              previous,
              write,
            );
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "value-input": {
            const previous = sheet.cells[key];
            sheet.cells[key] = applyCellContentWriteMetadata(
              parseBatchCellInput(
                this.resolveValuePasteInput(write.displayText, write.fallback),
                { format: write.format },
              ),
              previous,
              write,
            );
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "transfer": {
            sheet.cells[key] = createTransferredCell(this, write);
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
              autoExpansionTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "clear-input": {
            const existing = sheet.cells[key];
            if (!existing) break;

            const cleared = projectWorkbookCellMutation("clearContent", {
              preserved: existing,
            }) as CellData;
            const retainsValidationCell = Boolean(getDataValidationRuleForCoord(
              sheet.dataValidationRules,
              write,
            ));
            const retainsTableCell = tableBoundsBySheet.get(write.sheetId)?.some(
              (bounds) => boundsContainCoord(bounds, write),
            ) ?? false;
            if (
              !areWorkbookCellsEqual(cleared, { input: "", value: null })
              || retainsValidationCell
              || retainsTableCell
            ) {
              sheet.cells[key] = cleared;
            } else {
              delete sheet.cells[key];
            }
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "delete": {
            const existing = sheet.cells[key];
            if (!existing) break;
            const cleared = projectWorkbookCellMutation("clearAll", {
              preserved: existing,
            }) as CellData;
            if (areWorkbookCellsEqual(cleared, { input: "", value: null })) {
              delete sheet.cells[key];
            } else {
              sheet.cells[key] = cleared;
            }
            if (!rebuildFormulaPlan) {
              this.syncFormulaPlanCell(document, write.sheetId, key);
            }
            if (hasTables) {
              headerSyncTargets.push({ sheetId: write.sheetId, coord: write });
            }
            break;
          }
          case "format": {
            const format = cloneCellFormat(write.format);
            const existing = sheet.cells[key];

            if (format) {
              sheet.cells[key] = existing
                ? { ...existing, format }
                : { input: "", value: null, format };
              break;
            }

            if (!existing) break;
            const cleared = projectWorkbookCellMutation("clearFormatting", {
              preserved: existing,
            }) as CellData;
            if (areWorkbookCellsEqual(cleared, { input: "", value: null })) {
              delete sheet.cells[key];
              break;
            }
            sheet.cells[key] = cleared;
            break;
          }
        }
      }

      if (hasTables) {
        this.syncTableCellWriteMutations(
          document,
          headerSyncTargets,
          autoExpansionTargets,
          !rebuildFormulaPlan,
        );
      }
      this.applyBorderEdgePatches(document, borderEdgePatches);
      if (rangeStoreClearPlan) {
        const targetSheet = document.sheets[rangeStoreClearPlan.sheetId];
        if (!targetSheet) return;
        const clearBounds = rangeStoreClearPlan.ranges.map((range) => (
          normalizeBounds(range)
        ));
        const nextConditionalFormats = rangeStoreClearPlan.clearConditionalFormats
          ? this.normalizeConditionalFormatRules(
              targetSheet.conditionalFormats,
              { functionRegistry: this.formulaFunctionRegistry },
            ).flatMap((rule) => {
          const removeScopedRule = rule.scope && rule.ranges.some((range) => (
            clearBounds.some((bounds) => (
              intersectBounds(normalizeBounds(range), bounds) !== null
            ))
          ));
          if (removeScopedRule) return [];
          const nextRanges = rule.scope
            ? rule.ranges
            : rule.ranges.flatMap((range) => (
                subtractConditionalFormatRange(range, clearBounds)
              ));
          const originalAnchor = rule.ranges[0]
            ? normalizeBounds(rule.ranges[0]).topLeft
            : null;
          const nextAnchor = nextRanges[0]
            ? normalizeBounds(nextRanges[0]).topLeft
            : null;
          const condition = originalAnchor && nextAnchor
            && (
              originalAnchor.row !== nextAnchor.row
              || originalAnchor.col !== nextAnchor.col
            )
            ? rewriteConditionalFormatConditionFormulas(
                rule.condition,
                (formula) => translateFormulaReferences(
                  formula,
                  nextAnchor.row - originalAnchor.row,
                  nextAnchor.col - originalAnchor.col,
                ),
              )
            : rule.condition;
          return nextRanges.length > 0 || rule.scope
            ? [{ ...rule, ranges: nextRanges, condition }]
            : [];
            })
          : targetSheet.conditionalFormats;
        if (rangeStoreClearPlan.clearConditionalFormats) {
          if ((nextConditionalFormats?.length ?? 0) > 0) {
            targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
              nextConditionalFormats,
              { functionRegistry: this.formulaFunctionRegistry },
            );
          } else {
            delete targetSheet.conditionalFormats;
          }
        }

        if (rangeStoreClearPlan.clearDataValidation) {
          const nextDataValidationRules = (
            targetSheet.dataValidationRules ?? []
          ).flatMap((rule) => {
            const remaining = subtractDataValidationRuleRanges(
              rule,
              rangeStoreClearPlan.ranges,
            );
            return remaining ? [remaining] : [];
          });
          if (nextDataValidationRules.length > 0) {
            targetSheet.dataValidationRules = nextDataValidationRules;
          } else {
            delete targetSheet.dataValidationRules;
          }
        }
      }
    }, mutationOptions);
    return warnings.length > 0 ? { ok: true, warnings } : { ok: true };
  },

  createPreparedCellInputBatchTask(this: WorkbookKernelContext, sheetId: string, start: CellCoord, batch: PreparedCellInputBatch): PreparedCellInputBatchTask {
    const { start: ownedStart, batch: ownedBatch } =
      createOwnedPreparedCellInputCommand(start, batch);
    const originalCells = this.state.sheets[sheetId]?.cells;
    const canReplaceWholeCellMap = Object.keys(originalCells ?? {}).length === 0;
    const stagedCells: Record<string, CellData> = {};
    const deletedKeys: string[] = [];
    let rowOffset = 0;
    let colOffset = 0;
    let index = 0;
    const canStage = this.canUsePreparedCellInputFastPath(sheetId, ownedStart, ownedBatch);
    let complete = ownedBatch.rowLengths.length === 0 || !canStage;
    let committed = false;

    const prepareNext = (maxCells: number): boolean => {
      if (complete) return true;
      const limit = Number.isFinite(maxCells)
        ? Math.max(1, Math.floor(maxCells))
        : Number.MAX_SAFE_INTEGER;
      let preparedCount = 0;
      while (rowOffset < ownedBatch.rowLengths.length && preparedCount < limit) {
        const rowLength = ownedBatch.rowLengths[rowOffset] ?? 0;
        if (colOffset >= rowLength) {
          rowOffset += 1;
          colOffset = 0;
          continue;
        }
        const kind = ownedBatch.kinds[index];
        const key = cellKey(ownedStart.row + rowOffset, ownedStart.col + colOffset);
        const cell = (
          kind === PREPARED_CELL_INPUT_KIND.blank
            ? null
            : kind === PREPARED_CELL_INPUT_KIND.formula
              ? this.parseCellInput(getPreparedCellInput(ownedBatch, index))
              : createPreparedLiteralCellData(ownedBatch, index)
        );
        if (cell) {
          stagedCells[key] = cell;
        } else {
          deletedKeys.push(key);
        }
        index += 1;
        colOffset += 1;
        preparedCount += 1;
      }
      while (
        rowOffset < ownedBatch.rowLengths.length
        && colOffset >= (ownedBatch.rowLengths[rowOffset] ?? 0)
      ) {
        rowOffset += 1;
        colOffset = 0;
      }
      complete = rowOffset >= ownedBatch.rowLengths.length;
      return complete;
    };

    return {
      prepareNext,
      commit: (): CellWriteResult => {
        if (committed) return { ok: true };
        committed = true;
        if (
          !canStage
          || !this.canUsePreparedCellInputFastPath(sheetId, ownedStart, ownedBatch)
        ) {
          return this.writePreparedCellInputBatch(sheetId, ownedStart, ownedBatch);
        }
        while (!prepareNext(Number.POSITIVE_INFINITY)) {
          // Infinite preparation completes in one iteration.
        }
        const rowCount = ownedBatch.rowLengths.length;
        const bounds = normalizeBounds({
          start: ownedStart,
          end: {
            row: ownedStart.row + rowCount - 1,
            col: ownedStart.col + Math.max(ownedBatch.columnCount, 1) - 1,
          },
        });
        this.updateDocument((document) => {
          const targetSheet = document.sheets[sheetId];
          if (!targetSheet) return;
          if (
            canReplaceWholeCellMap
            && targetSheet.cells === originalCells
            && Object.keys(targetSheet.cells).length === 0
          ) {
            targetSheet.cells = stagedCells;
          } else {
            for (const key in stagedCells) {
              targetSheet.cells[key] = stagedCells[key]!;
            }
            for (const key of deletedKeys) {
              delete targetSheet.cells[key];
            }
          }
          this.expandSheetGridSizeInDocument(
            document,
            sheetId,
            bounds.bottomRight.row + 1,
            bounds.bottomRight.col + 1,
          );
        }, this.getPreparedCellInputMutationOptions(sheetId, bounds, ownedBatch));
        return { ok: true };
      },
    };
  },

  writePreparedCellInputBatch(this: WorkbookKernelContext, sheetId: string, start: CellCoord, batch: PreparedCellInputBatch): CellWriteResult {
    const { start: ownedStart, batch: ownedBatch } =
      createOwnedPreparedCellInputCommand(start, batch);
    const rowCount = ownedBatch.rowLengths.length;
    if (rowCount === 0) return { ok: true };
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return { ok: true };
    const bounds = normalizeBounds({
      start: ownedStart,
      end: {
        row: ownedStart.row + rowCount - 1,
        col: ownedStart.col + Math.max(ownedBatch.columnCount, 1) - 1,
      },
    });
    const needsSemanticFallback = !this.canUsePreparedCellInputFastPath(
      sheetId,
      ownedStart,
      ownedBatch,
    );

    if (needsSemanticFallback) {
      const writes: CellWrite[] = [];
      let index = 0;
      for (let rowOffset = 0; rowOffset < rowCount; rowOffset++) {
        const rowLength = ownedBatch.rowLengths[rowOffset] ?? 0;
        for (let colOffset = 0; colOffset < rowLength; colOffset++, index++) {
          const row = ownedStart.row + rowOffset;
          const col = ownedStart.col + colOffset;
          const kind = ownedBatch.kinds[index];
          if (kind === PREPARED_CELL_INPUT_KIND.blank) {
            if (this.getCellData(sheetId, row, col)) {
              writes.push({ kind: "delete", sheetId, row, col });
            }
            continue;
          }
          if (kind === PREPARED_CELL_INPUT_KIND.formula) {
            writes.push({
              kind: "input",
              sheetId,
              row,
              col,
              input: getPreparedCellInput(ownedBatch, index),
              commentThread: null,
              hyperlink: null,
              note: null,
            });
            continue;
          }
          const cell = createPreparedLiteralCellData(ownedBatch, index);
          const source = cell.source?.kind === "formula" ? undefined : cell.source;
          writes.push({
            kind: "literal-value",
            sheetId,
            row,
            col,
            input: cell.input,
            value: cell.value,
            commentThread: null,
            hyperlink: null,
            note: null,
            ...(source ? { source } : {}),
            ...(cell.format ? { format: cell.format } : {}),
          });
        }
      }
      return this.writeCells(writes, { formulaPlan: "rebuild" });
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      let index = 0;
      for (let rowOffset = 0; rowOffset < rowCount; rowOffset++) {
        const rowLength = ownedBatch.rowLengths[rowOffset] ?? 0;
        for (let colOffset = 0; colOffset < rowLength; colOffset++, index++) {
          const key = cellKey(ownedStart.row + rowOffset, ownedStart.col + colOffset);
          const kind = ownedBatch.kinds[index];
          if (kind === PREPARED_CELL_INPUT_KIND.blank) {
            delete targetSheet.cells[key];
          } else if (kind === PREPARED_CELL_INPUT_KIND.formula) {
            targetSheet.cells[key] = this.parseCellInput(
              getPreparedCellInput(ownedBatch, index),
            );
          } else {
            targetSheet.cells[key] = createPreparedLiteralCellData(ownedBatch, index);
          }
        }
      }
      this.expandSheetGridSizeInDocument(
        document,
        sheetId,
        bounds.bottomRight.row + 1,
        bounds.bottomRight.col + 1,
      );
    }, this.getPreparedCellInputMutationOptions(sheetId, bounds, ownedBatch));
    return { ok: true };
  },

  getPreparedCellInputMutationOptions(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds, batch: PreparedCellInputBatch): DocumentMutationOptions {
    const hasTrackedFormulas = Object.values(this.formulaRecalcPlan.formulas)
      .some((formulas) => Object.keys(formulas).length > 0)
      || Object.values(this.formulaRecalcPlan.parseErrors)
        .some((errors) => Object.keys(errors).length > 0);
    const containsFormulaInput = batch.kinds.includes(
      PREPARED_CELL_INPUT_KIND.formula,
    );
    const needsFormulaWork = hasTrackedFormulas || containsFormulaInput;
    return {
      dirtyPivotSourceRanges: [{ sheetId, range: boundsToRegion(bounds) }],
      formulaPlan: needsFormulaWork ? "rebuild" : "preserve",
      recalc: needsFormulaWork,
    };
  },

  canUsePreparedCellInputFastPath(this: WorkbookKernelContext, sheetId: string, start: CellCoord, batch: PreparedCellInputBatch): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || batch.rowLengths.length === 0) return false;
    const bounds = normalizeBounds({
      start,
      end: {
        row: start.row + batch.rowLengths.length - 1,
        col: start.col + Math.max(batch.columnCount, 1) - 1,
      },
    });
    return (sheet.dataValidationRules?.length ?? 0) === 0
      && !Object.values(this.state.tables).some((table) => table.sheetId === sheetId)
      && !this.hasPivotGeneratedRegionIntersection(sheetId, bounds);
  },

  clearCells(this: WorkbookKernelContext, sheetId: string, coords: Iterable<CellCoord>): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const uniqueTargets = new Map<string, CellCoord>();
    for (const coord of coords) {
      const target = this.resolveSheetCoord(sheet, coord);
      uniqueTargets.set(cellKey(target.row, target.col), target);
    }
    const preflight = this.preflightRangeBundleClear(
      sheetId,
      uniqueTargets.values(),
      [],
    );
    if (!preflight.ok) return preflight;
    const writes = [...uniqueTargets.values()].map((target) => ({
      kind: "clear-input" as const,
      sheetId,
      row: target.row,
      col: target.col,
    }));
    return this.writeCells(writes, {
      formulaPlan: writes.length >= MIN_BULK_CELL_WRITE_COUNT
        ? "rebuild"
        : "preserve",
    });
  },

  clearRangeBundle(
    this: WorkbookKernelContext,
    sheetId: string,
    coords: Iterable<CellCoord>,
    ranges: readonly SelectionRange[],
    borderEdgePatches: readonly BorderEdgePatch[],
    options: WriteCellsOptions = {},
  ): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const uniqueTargets = new Map<string, CellCoord>();
    for (const coord of coords) {
      const target = this.resolveSheetCoord(sheet, coord);
      uniqueTargets.set(cellKey(target.row, target.col), target);
    }
    const preflight = this.preflightRangeBundleClear(
      sheetId,
      uniqueTargets.values(),
      borderEdgePatches,
    );
    if (!preflight.ok) return preflight;
    const writes = [...uniqueTargets.values()].map((target) => ({
      kind: "delete" as const,
      sheetId,
      row: target.row,
      col: target.col,
    }));
    return this.writeCellsWithBorderEdges(
      writes,
      {
        ...options,
        formulaPlan: options.formulaPlan ?? (writes.length >= MIN_BULK_CELL_WRITE_COUNT
          ? "rebuild"
          : "preserve"),
      },
      borderEdgePatches.map((patch) => ({ ...patch, sheetId })),
      {
        clearConditionalFormats: true,
        clearDataValidation: true,
        sheetId,
        ranges,
      },
    );
  },

  clearRangeFormattingBundle(
    this: WorkbookKernelContext,
    sheetId: string,
    coords: Iterable<CellCoord>,
    ranges: readonly SelectionRange[],
    borderEdgePatches: readonly BorderEdgePatch[],
  ): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const uniqueTargets = new Map<string, CellCoord>();
    for (const coord of coords) {
      const target = this.resolveSheetCoord(sheet, coord);
      uniqueTargets.set(cellKey(target.row, target.col), target);
    }
    const preflight = this.preflightRangeBundleClear(
      sheetId,
      uniqueTargets.values(),
      borderEdgePatches,
    );
    if (!preflight.ok) return preflight;
    const writes = [...uniqueTargets.values()].map((target) => ({
      kind: "format" as const,
      sheetId,
      row: target.row,
      col: target.col,
      format: undefined,
    }));
    return this.writeCellsWithBorderEdges(
      writes,
      { formulaPlan: "preserve", recalc: false, reapplyFilters: false },
      borderEdgePatches.map((patch) => ({ ...patch, sheetId })),
      {
        clearConditionalFormats: true,
        clearDataValidation: false,
        sheetId,
        ranges,
      },
    );
  },

  preflightRangeBundleClear(
    this: WorkbookKernelContext,
    sheetId: string,
    coords: Iterable<CellCoord>,
    borderEdgePatches: readonly BorderEdgePatch[],
  ): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const targets = [...coords].map((coord) => {
      const target = this.resolveSheetCoord(sheet, coord);
      return { sheetId, row: target.row, col: target.col };
    });
    const borderTargets = this.getBorderEdgePatchTargets(
      borderEdgePatches.map((patch) => ({ ...patch, sheetId })),
    );
    const allTargets = [...targets, ...borderTargets];
    return this.rejectProtectedPivotCellWrites(allTargets)
      ?? rejectPartialSpillCellClears(sheetId, sheet, allTargets)
      ?? { ok: true };
  },

  formatCells(this: WorkbookKernelContext, sheetId: string, coords: Iterable<CellCoord>, format: Partial<CellFormat>): CellWriteResult {
    const sheet = this.state.sheets[sheetId];
    const targets = [...coords].map((coord) => this.resolveSheetCoord(sheet, coord));
    const rejection = this.rejectProtectedPivotCellWrites(
      targets.map((coord) => ({ sheetId, row: coord.row, col: coord.col })),
    );
    if (rejection) return rejection;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const formatted = new Set<string>();
      for (const coord of targets) {
        const target = this.resolveSheetCoord(sheet, coord);
        const key = cellKey(target.row, target.col);
        if (formatted.has(key)) continue;
        formatted.add(key);
        if (!sheet.cells[key]) {
          sheet.cells[key] = { input: "", value: null };
        }
        sheet.cells[key].format = mergeCellFormats(sheet.cells[key].format, format);
      }
    }, {
      recalc: false,
      dirtyPivotSourceCells: targets.map(
        (target) => `${sheetId}!${cellKey(target.row, target.col)}`,
      ),
    });
    return { ok: true };
  },

  formatCellPatches(this: WorkbookKernelContext, sheetId: string, patches: Iterable<CellFormatPatch>): CellWriteResult {
    const entries = [...patches];
    const sheet = this.state.sheets[sheetId];
    const rejection = this.rejectProtectedPivotCellWrites(
      entries.map((patch) => {
        const target = this.resolveSheetCoord(sheet, patch.coord);
        return { sheetId, row: target.row, col: target.col };
      }),
    );
    if (rejection) return rejection;

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const mergedPatches = new Map<string, Partial<CellFormat>>();
      for (const patch of entries) {
        const target = this.resolveSheetCoord(sheet, patch.coord);
        const key = cellKey(target.row, target.col);
        mergedPatches.set(key, {
          ...mergedPatches.get(key),
          ...patch.format,
        });
      }

      for (const [key, format] of mergedPatches) {
        if (!sheet.cells[key]) {
          sheet.cells[key] = { input: "", value: null };
        }
        sheet.cells[key].format = mergeCellFormats(sheet.cells[key].format, format);
      }
    }, {
      recalc: false,
      dirtyPivotSourceCells: entries.map((patch) => {
        const target = this.resolveSheetCoord(sheet, patch.coord);
        return `${sheetId}!${cellKey(target.row, target.col)}`;
      }),
    });
    return { ok: true };
  },

  addConditionalFormatRule(this: WorkbookKernelContext, sheetId: string, input: Omit<ConditionalFormatRuleInput, "id"> & { id?: string }): string | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    if (input.scope && !this.isValidConditionalFormatPivotScope(sheetId, input.scope)) {
      return null;
    }
    const ranges = input.scope
      ? this.pivotOrchestrator.resolveConditionalFormatScope(sheetId, input.scope)
      : input.ranges;
    if (!areRangesWithinWorksheet(this, sheetId, ranges)) return null;
    const suppliedId = input.id?.trim();
    if (
      suppliedId
      && (
        !isValidConditionalFormatId(suppliedId)
        || (sheet.conditionalFormats ?? []).some((rule) => rule.id === suppliedId)
      )
    ) return null;
    const rule = this.normalizeConditionalFormatRule({
      ...input,
      ranges,
      id: suppliedId || "cf-1",
      priority: 0,
    }, 0, { functionRegistry: this.formulaFunctionRegistry });
    if (!rule) return null;

    const previousCounter = this.conditionalFormatCounter;
    const reservation = suppliedId
      ? null
      : planGeneratedIds(
          previousCounter,
          1,
          "cf-",
          "Conditional-format",
        );
    const suppliedOrdinal = suppliedId
      ? getGeneratedIdOrdinal(suppliedId, "cf-")
      : null;
    const id = suppliedId || reservation!.ids[0]!;
    const publishedRule = { ...rule, id };
    this.conditionalFormatCounter = reservation?.nextCounter
      ?? Math.max(previousCounter, suppliedOrdinal ?? 0);

    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const existingRules = this.normalizeConditionalFormatRules(
        sheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      )
        .map((existing) => ({
          ...existing,
          priority: existing.priority + 1,
        }));
      sheet.conditionalFormats = this.normalizeConditionalFormatRules(
        [publishedRule, ...existingRules],
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }, { recalc: false });

    return id;
  },

  updateConditionalFormatRule(this: WorkbookKernelContext, sheetId: string, ruleId: string, input: Omit<ConditionalFormatRuleInput, "id" | "priority">): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    const existingRule = existingRules.find((rule) => rule.id === ruleId);
    if (!existingRule) return false;
    if (input.scope && !this.isValidConditionalFormatPivotScope(sheetId, input.scope)) {
      return false;
    }

    const ranges = input.scope
      ? this.pivotOrchestrator.resolveConditionalFormatScope(sheetId, input.scope)
      : input.ranges;
    if (!areRangesWithinWorksheet(this, sheetId, ranges)) return false;
    const nextRule = this.normalizeConditionalFormatRule({
      ...input,
      ranges,
      id: ruleId,
      priority: existingRule.priority,
    }, existingRule.priority, { functionRegistry: this.formulaFunctionRegistry });
    if (!nextRule) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
      const index = rules.findIndex((rule) => rule.id === ruleId);
      if (index < 0) return;

      rules[index] = nextRule;
      targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
        rules,
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }, { recalc: false });

    return true;
  },

  deleteConditionalFormatRule(this: WorkbookKernelContext, sheetId: string, ruleId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    if (!existingRules.some((rule) => rule.id === ruleId)) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      )
        .filter((rule) => rule.id !== ruleId);
      if (rules.length > 0) {
        targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
          rules,
          { functionRegistry: this.formulaFunctionRegistry },
        );
      } else {
        delete targetSheet.conditionalFormats;
      }
    }, { recalc: false });

    return true;
  },

  clearConditionalFormatRules(this: WorkbookKernelContext, sheetId: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    if (existingRules.length === 0) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;
      delete targetSheet.conditionalFormats;
    }, { recalc: false });

    return true;
  },

  clearConditionalFormatRulesInRanges(this: WorkbookKernelContext, sheetId: string, ranges: SelectionRange[]): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet || ranges.length === 0) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    if (existingRules.length === 0) return false;

    const clearBounds = ranges.map((range) => normalizeBounds(range));
    const hasOverlap = existingRules.some((rule) => (
      rule.ranges.some((range) => (
        clearBounds.some((bounds) => intersectBounds(normalizeBounds(range), bounds) !== null)
      ))
    ));
    if (!hasOverlap) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const nextRules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      )
        .flatMap((rule) => {
          const removeScopedRule = rule.scope && rule.ranges.some((range) => (
            clearBounds.some((bounds) => (
              intersectBounds(normalizeBounds(range), bounds) !== null
            ))
          ));
          if (removeScopedRule) return [];
          const nextRanges = rule.scope
            ? rule.ranges
            : rule.ranges.flatMap((range) => (
                subtractConditionalFormatRange(range, clearBounds)
              ));
          const originalAnchor = rule.ranges[0]
            ? normalizeBounds(rule.ranges[0]).topLeft
            : null;
          const nextAnchor = nextRanges[0]
            ? normalizeBounds(nextRanges[0]).topLeft
            : null;
          const condition = originalAnchor && nextAnchor
            && (originalAnchor.row !== nextAnchor.row || originalAnchor.col !== nextAnchor.col)
            ? rewriteConditionalFormatConditionFormulas(
                rule.condition,
                (formula) => translateFormulaReferences(
                  formula,
                  nextAnchor.row - originalAnchor.row,
                  nextAnchor.col - originalAnchor.col,
                ),
              )
            : rule.condition;
          return nextRanges.length > 0 || rule.scope
            ? [{ ...rule, ranges: nextRanges, condition }]
            : [];
        });

      if (nextRules.length > 0) {
        targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
          nextRules,
          { functionRegistry: this.formulaFunctionRegistry },
        );
      } else {
        delete targetSheet.conditionalFormats;
      }
    }, { recalc: false });

    return true;
  },

  moveConditionalFormatRule(this: WorkbookKernelContext, sheetId: string, ruleId: string, direction: "up" | "down"): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    const currentIndex = existingRules.findIndex((rule) => rule.id === ruleId);
    if (currentIndex < 0) return false;

    const nextIndex = direction === "up" ? currentIndex - 1 : currentIndex + 1;
    if (nextIndex < 0 || nextIndex >= existingRules.length) return false;

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
      const index = rules.findIndex((rule) => rule.id === ruleId);
      const swapIndex = direction === "up" ? index - 1 : index + 1;
      if (index < 0 || swapIndex < 0 || swapIndex >= rules.length) return;

      const [rule] = rules.splice(index, 1);
      rules.splice(swapIndex, 0, rule);
      targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
        rules.map((existing, priority) => ({ ...existing, priority })),
        { functionRegistry: this.formulaFunctionRegistry },
      );
    }, { recalc: false });

    return true;
  },

  duplicateConditionalFormatRule(this: WorkbookKernelContext, sheetId: string, ruleId: string): string | null {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return null;

    const existingRules = this.normalizeConditionalFormatRules(
      sheet.conditionalFormats,
      { functionRegistry: this.formulaFunctionRegistry },
    );
    const existingIndex = existingRules.findIndex((rule) => rule.id === ruleId);
    if (existingIndex < 0) return null;

    const id = this.nextConditionalFormatRuleId();
    let duplicated = false;
    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const rules = this.normalizeConditionalFormatRules(
        targetSheet.conditionalFormats,
        { functionRegistry: this.formulaFunctionRegistry },
      );
      const index = rules.findIndex((rule) => rule.id === ruleId);
      if (index < 0) return;

      const sourceRule = rules[index];
      const duplicateRule = this.normalizeConditionalFormatRule({
        ...sourceRule,
        id,
        priority: index + 1,
      }, index + 1, { functionRegistry: this.formulaFunctionRegistry });
      if (!duplicateRule) return;

      rules.splice(index + 1, 0, duplicateRule);
      targetSheet.conditionalFormats = this.normalizeConditionalFormatRules(
        rules.map((rule, priority) => ({ ...rule, priority })),
        { functionRegistry: this.formulaFunctionRegistry },
      );
      duplicated = true;
    }, { recalc: false });

    return duplicated ? id : null;
  },

  patchBorderEdges(this: WorkbookKernelContext, sheetId: string, patches: Iterable<BorderEdgePatch>): CellWriteResult {
    const entries = [...patches].map((patch) => ({ ...patch, sheetId }));
    assertValidBorderEdgePatches(this, entries);
    const rejection = this.rejectProtectedPivotCellWrites(
      this.getBorderEdgePatchTargets(entries),
    );
    if (rejection) return rejection;

    this.updateDocument((document) => {
      this.applyBorderEdgePatches(document, entries);
    }, { recalc: false });
    return { ok: true };
  },

  getBorderEdgePatchTargets(this: WorkbookKernelContext, entries: readonly SheetBorderEdgePatch[]): Array<{ sheetId: string; row: number; col: number }> {
    return entries.flatMap((patch) => {
      const edge = parseBorderEdgeKey(patch.key);
      if (!edge) return [];
      const owners: BorderEdgeOwner[] = patch.owner
        ? [patch.owner]
        : ["start", "end"];
      return owners.flatMap((owner) => {
        const coord = getOwnerCellForBorderEdge(edge, owner);
        return coord
          ? [{ sheetId: patch.sheetId, row: coord.row, col: coord.col }]
          : [];
      });
    });
  },

  applyBorderEdgePatches(this: WorkbookKernelContext, document: SpreadsheetDocumentState, entries: readonly SheetBorderEdgePatch[]): void {
    const mergedPatches = new Map<string, SheetBorderEdgePatch>();
    for (const patch of entries) {
      mergedPatches.set(`${patch.sheetId}:${patch.key}:${patch.owner ?? "both"}`, {
        ...patch,
        style: patch.style ? createBorderStyle(patch.style) : null,
      });
    }

    for (const patch of mergedPatches.values()) {
      const sheet = document.sheets[patch.sheetId];
      if (!sheet) continue;
      const grid = {
        rows: sheet.gridRows ?? document.config.rows,
        cols: sheet.gridCols ?? document.config.cols,
      };
      const candidateOwners: BorderEdgeOwner[] = patch.owner
        ? [patch.owner]
        : ["start", "end"];
      const owners = candidateOwners.filter((owner) => (
        !patch.style || isCanonicalBorderEdgeOwnerInGrid(patch.key, owner, grid)
      ));
      let nextEdge = normalizeBorderEdge(sheet.borderEdges[patch.key]);

      for (const owner of owners) {
        let order = 0;
        if (patch.style) {
          if (patch.order !== undefined) {
            order = patch.order;
          } else {
            if (this.nextBorderWriteOrder >= Number.MAX_SAFE_INTEGER) {
              throw new RangeError("Border write-order space is exhausted.");
            }
            order = this.nextBorderWriteOrder;
            this.nextBorderWriteOrder += 1;
          }
        }
        nextEdge = withBorderEdgeContribution(
          nextEdge,
          owner,
          patch.style,
          order,
        ) ?? {};
      }

      if (nextEdge.start || nextEdge.end) {
        sheet.borderEdges[patch.key] = nextEdge;
      } else {
        delete sheet.borderEdges[patch.key];
      }
    }
  },

  getPivotGeneratedCellData(this: WorkbookKernelContext, sheetId: string, row: number, col: number): CellData | undefined {
    const match = this.getPivotGeneratedCell(sheetId, row, col);
    if (!match) return undefined;

    const storedCell = this.state.sheets[sheetId]?.cells[cellKey(row, col)];
    if (
      storedCell
      && (
        storedCell.input.trim() !== ""
        || storedCell.value !== null
        || storedCell.spill !== undefined
      )
    ) {
      return undefined;
    }

    const storedFormat = cloneCellFormat(storedCell?.format);
    const generatedFormat = {
      ...(match.cell.indentLevel && match.cell.indentLevel > 0
        ? { indent: match.cell.indentLevel }
        : {}),
      ...(match.cell.displayFormat
        ? { displayFormat: match.cell.displayFormat }
        : {}),
    };
    const format = Object.keys(generatedFormat).length > 0
      ? mergeCellFormats(storedFormat, generatedFormat)
      : storedFormat;
    return {
      input: "",
      value: clonePivotCellValue(match.cell.value),
      ...(match.cell.source ? { source: { ...match.cell.source } } : {}),
      ...(format ? { format } : {}),
    };
  },

  hasPivotGeneratedRegionIntersection(this: WorkbookKernelContext, sheetId: string, bounds: RectBounds): boolean {
    return this.pivotOrchestrator.hasGeneratedRegionIntersection(sheetId, bounds);
  },

  getCellWriteValidationInput(this: WorkbookKernelContext, write: CellWrite): string | null {
    switch (write.kind) {
      case "input":
      case "literal-value":
        return write.input;
      case "transfer":
        return write.input ?? write.payload.input;
      case "value-input":
        return write.displayText;
      case "clear-input":
      case "delete":
        return "";
      case "format":
        return null;
    }
  },

  createDataValidationError(this: WorkbookKernelContext, sheetId: string, coord: CellCoord, result: DataValidationCheckResult, validationDocument?: SpreadsheetDocumentState): DataValidationError {
    const rule = result.rule;
    const values = rule?.condition.kind === "list"
      ? (result.sourceError
          ? ""
          : (validationDocument
              ? resolveDataValidationSourceInDocument(
                  this,
                  validationDocument,
                  rule.condition.source,
                  sheetId,
                )
              : this.resolveDataValidationSource(rule.condition.source, sheetId))
            .values.join(", "))
      : "";
    const usesDefaultBooleanMessage = rule?.condition.kind === "boolean"
      && result.message?.message === undefined;
    const usesDefaultNumericMessage = rule?.condition.kind === "number"
      && result.message?.message === undefined;
    const usesDefaultCustomFormulaMessage = rule?.condition.kind === "customFormula"
      && result.message?.message === undefined;
    const defaultNumericFeedback = rule?.condition.kind === "number"
      ? getDefaultNumericDataValidationFeedback(rule.condition.mode, "error")
      : null;
    return {
      code: "dataValidation",
      message: result.sourceError?.message
        ?? result.message?.message
        ?? (rule?.condition.kind === "boolean"
          ? "Enter TRUE or FALSE."
          : rule?.condition.kind === "number"
            ? defaultNumericFeedback!.message
            : rule?.condition.kind === "customFormula"
              ? "Enter a value that satisfies the custom formula."
            : `Choose one of: ${values}`),
      sheetId,
      coord: { row: coord.row, col: coord.col },
      ruleId: rule?.id ?? "",
      behavior: result.behavior ?? "reject",
      ...(rule?.condition.kind ? { conditionKind: rule.condition.kind } : {}),
      ...(usesDefaultBooleanMessage ? { messageCode: "booleanError" as const } : {}),
      ...(usesDefaultNumericMessage
        ? { messageCode: defaultNumericFeedback!.messageCode }
        : {}),
      ...(usesDefaultCustomFormulaMessage
        ? { messageCode: "customFormulaError" as const }
        : {}),
      ...(result.sourceError ? { sourceError: result.sourceError } : {}),
    };
  },

  createDataValidationWarning(this: WorkbookKernelContext, sheetId: string, coord: CellCoord, result: DataValidationCheckResult, validationDocument?: SpreadsheetDocumentState): DataValidationWarning {
    const rule = result.rule;
    const values = rule?.condition.kind === "list"
      ? (result.sourceError
          ? ""
          : (validationDocument
              ? resolveDataValidationSourceInDocument(
                  this,
                  validationDocument,
                  rule.condition.source,
                  sheetId,
                )
              : this.resolveDataValidationSource(rule.condition.source, sheetId))
            .values.join(", "))
      : "";
    const usesDefaultBooleanMessage = rule?.condition.kind === "boolean"
      && result.message?.message === undefined;
    const usesDefaultNumericMessage = rule?.condition.kind === "number"
      && result.message?.message === undefined;
    const usesDefaultCustomFormulaMessage = rule?.condition.kind === "customFormula"
      && result.message?.message === undefined;
    const defaultNumericFeedback = rule?.condition.kind === "number"
      ? getDefaultNumericDataValidationFeedback(rule.condition.mode, "warning")
      : null;
    return {
      code: "dataValidationWarning",
      message: result.sourceError?.message
        ?? result.message?.message
        ?? (rule?.condition.kind === "boolean"
          ? "This value is not TRUE or FALSE."
          : rule?.condition.kind === "number"
            ? defaultNumericFeedback!.message
            : rule?.condition.kind === "customFormula"
              ? "This value does not satisfy the custom formula."
            : `This value is not in the allowed list: ${values}`),
      sheetId,
      coord: { row: coord.row, col: coord.col },
      ruleId: rule?.id ?? "",
      behavior: "warn",
      ...(rule?.condition.kind ? { conditionKind: rule.condition.kind } : {}),
      ...(usesDefaultBooleanMessage ? { messageCode: "booleanWarning" as const } : {}),
      ...(usesDefaultNumericMessage
        ? { messageCode: defaultNumericFeedback!.messageCode }
        : {}),
      ...(usesDefaultCustomFormulaMessage
        ? { messageCode: "customFormulaWarning" as const }
        : {}),
      ...(result.sourceError ? { sourceError: result.sourceError } : {}),
    };
  },

  rejectProtectedPivotCellWrites(this: WorkbookKernelContext, targets: Iterable<Pick<CellWriteBase, "sheetId" | "row" | "col">>): CellWriteResult | null {
    if (Object.keys(this.state.pivotTables).length === 0) return null;
    for (const target of targets) {
      const match = this.getPivotGeneratedCell(
        target.sheetId,
        target.row,
        target.col,
      );
      if (!match) continue;
      return {
        ok: false,
        error: {
          code: "protectedPivotTableRegion",
          message: "PivotTable result cells cannot be edited directly.",
          pivotTableId: match.pivotTableId,
          sheetId: target.sheetId,
          coord: { row: target.row, col: target.col },
          range: {
            start: { ...match.region.range.start },
            end: { ...match.region.range.end },
          },
        },
      };
    }
    return null;
  },

  normalizeConditionalFormatRule(this: WorkbookKernelContext, input: ConditionalFormatRuleInput, fallbackPriority = 0, options: ConditionalFormatNormalizationOptions = {
      functionRegistry: this.formulaFunctionRegistry,
    }): ConditionalFormatRule | null {
    return normalizeConditionalFormatRule(input, fallbackPriority, options);
  },

  isValidConditionalFormatPivotScope(this: WorkbookKernelContext, sheetId: string, scope: ConditionalFormatPivotScope): boolean {
    const pivotTable = this.pivotOrchestrator.get(scope.pivotTableId);
    return pivotTable?.sheetId === sheetId
      && pivotTable.definition.measures.some((measure) => (
        measure.id === scope.measureId
      ));
  },

  normalizeConditionalFormatRules(this: WorkbookKernelContext, rules: ConditionalFormatRule[] | undefined, options: ConditionalFormatNormalizationOptions = {
      functionRegistry: this.formulaFunctionRegistry,
    }): ConditionalFormatRule[] {
    return normalizeConditionalFormatRules(rules, options);
  },

  normalizeSheetConditionalFormats(this: WorkbookKernelContext, sheet: Worksheet, options: ConditionalFormatNormalizationOptions = {
      functionRegistry: this.formulaFunctionRegistry,
    }): void {
    normalizeSheetConditionalFormats(sheet, options);
  },
};
export type CellsMethods = typeof cellsMethods;
