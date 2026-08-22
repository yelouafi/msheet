import { cloneConditionalFormatRules } from "@msheet/conditional-formatting";
import {
  getOwnerCellForBorderEdge,
  isBorderEdgeKeyInBounds,
  normalizeBorderEdge,
  parseBorderEdgeKey,
} from "@msheet/core/borders";
import {
  doBoundsIntersect,
  isBoundsContained,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import type {
  CellCoord,
  CellHyperlink,
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
  Worksheet,
} from "@msheet/core/types";
import {
  cloneWorkbookCellMaterialization,
  cloneWorkbookCellTransferPayload,
} from "./cell-transfer";
import { rewriteConditionalFormatConditionFormulas } from "./conditional-format-formulas";
import {
  cloneDataValidationRules,
  rewriteDataValidationConditionFormulas,
} from "./data-validation";
import { cloneDocument } from "./document-snapshot";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import type {
  WorkbookRangeMoveDestinationWrite,
  WorkbookRangeMoveBundleInput,
  WorkbookRangeMoveBundleResult,
  WorkbookRangeMoveTargetPlacement,
} from "./range-move-bundle";
import { isWorkbookRangeMoveDestinationWrite } from "./range-move-bundle";
import {
  preflightWorkbookCellFormulaForMove,
  preflightWorkbookConditionalFormatRuleFormulasForMove,
  preflightWorkbookDataValidationRuleFormulasForMove,
  preflightWorkbookReferenceMove,
  rewriteWorkbookCellReferenceFieldsForMove,
  rewriteWorkbookConditionalFormatRuleFormulasForMove,
  rewriteWorkbookDataValidationRuleReferencesForMove,
  rewriteWorkbookReferencesForMove,
  type WorkbookReferenceMoveRuleOwner,
} from "./reference-move";
import {
  rewriteFormulaReferencesForStructuralEdit,
  transformRangeForStructuralEdit,
  type StructuralEdit,
} from "./structural";
import type {
  CellWriteResult,
  BorderEdgePatch,
  Listener,
  PersistenceAdapter,
  WorkbookReferenceMoveError,
} from "./workbook-kernel-shared";

function enumerateBounds(bounds: RectBounds): CellCoord[] {
  const coords: CellCoord[] = [];
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      coords.push({ row, col });
    }
  }
  return coords;
}

function isCoordInBounds(bounds: RectBounds, coord: CellCoord): boolean {
  return coord.row >= bounds.topLeft.row
    && coord.row <= bounds.bottomRight.row
    && coord.col >= bounds.topLeft.col
    && coord.col <= bounds.bottomRight.col;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function isValidTargetPlacement(
  value: unknown,
): value is WorkbookRangeMoveTargetPlacement {
  if (!isRecord(value)) return false;
  const keys = Object.keys(value);
  if (value.kind === "overwrite") return keys.length === 1;
  return value.kind === "insertCells"
    && (value.shift === "down" || value.shift === "right")
    && keys.length === 2;
}

function getTargetPlacement(
  input: WorkbookRangeMoveBundleInput,
): WorkbookRangeMoveTargetPlacement {
  return input.targetPlacement ?? { kind: "overwrite" };
}

function isValidMoveCoord(coord: unknown): coord is CellCoord {
  return isRecord(coord)
    && typeof coord.row === "number"
    && Number.isSafeInteger(coord.row)
    && coord.row >= 0
    && typeof coord.col === "number"
    && Number.isSafeInteger(coord.col)
    && coord.col >= 0;
}

function isValidMoveRange(range: unknown): range is SelectionRange {
  return isRecord(range)
    && isValidMoveCoord(range.start)
    && isValidMoveCoord(range.end);
}

function hasValidTargetMetadataShape(value: unknown): boolean {
  if (!isRecord(value)) return false;
  const plan = value as Record<string, unknown>;
  if (
    !Array.isArray(plan.borderPatches)
    || !Array.isArray(plan.conditionalFormats)
    || !Array.isArray(plan.dataValidationRules)
    || !Array.isArray(plan.targetCoords)
    || !Array.isArray(plan.targetRanges)
  ) return false;
  if (!plan.targetCoords.every(isValidMoveCoord)) return false;
  if (!plan.targetRanges.every(isValidMoveRange)) return false;
  if (!plan.borderPatches.every((patch) => (
    isRecord(patch)
    && typeof patch.key === "string"
    && (patch.style === null || isRecord(patch.style))
    && (
      patch.owner === undefined
      || patch.owner === "start"
      || patch.owner === "end"
    )
    && (
      patch.order === undefined
      || (
        typeof patch.order === "number"
        && Number.isFinite(patch.order)
      )
    )
  ))) return false;
  const hasValidRuleRanges = (rule: unknown): boolean => (
    isRecord(rule)
    && Array.isArray(rule.ranges)
    && rule.ranges.every(isValidMoveRange)
    && isRecord(rule.condition)
  );
  return plan.conditionalFormats.every((rule) => (
    hasValidRuleRanges(rule)
    && isRecord(rule)
    && isRecord(rule.format)
  )) && plan.dataValidationRules.every(hasValidRuleRanges);
}

function referenceMoveError(
  code: WorkbookReferenceMoveError["code"],
  message: string,
  coord?: CellCoord,
): WorkbookRangeMoveBundleResult {
  return {
    ok: false,
    error: {
      code,
      message,
      ...(coord ? { coord: { ...coord } } : {}),
    },
  };
}

function getTargetBounds(input: WorkbookRangeMoveBundleInput): RectBounds {
  const source = normalizeBounds(input.sourceRange);
  return {
    topLeft: { ...input.targetStart },
    bottomRight: {
      row: input.targetStart.row + source.bottomRight.row - source.topLeft.row,
      col: input.targetStart.col + source.bottomRight.col - source.topLeft.col,
    },
  };
}

function getInvalidMoveInputError(
  host: WorkbookKernelContext,
  input: unknown,
): WorkbookRangeMoveBundleResult | null {
  if (!isRecord(input)) {
    return referenceMoveError(
      "invalidMoveInput",
      "A range move requires a complete object input.",
    );
  }
  if (input.sourceRuntimeIdentity !== host.runtimeIdentity) {
    return referenceMoveError(
      "foreignSource",
      "The cut source belongs to a different workbook runtime.",
    );
  }
  if (
    !Number.isSafeInteger(input.sourceRuntimeRevision)
    || input.sourceRuntimeRevision !== host.runtimeRevision
  ) {
    return referenceMoveError(
      "staleSource",
      "The workbook changed after the cut source was captured.",
    );
  }
  if (
    typeof input.sourceSheetId !== "string"
    || typeof input.targetSheetId !== "string"
  ) {
    return referenceMoveError(
      "invalidMoveInput",
      "A range move requires string source and target worksheet ids.",
    );
  }
  const sourceSheet = host.state.sheets[input.sourceSheetId];
  const targetSheet = host.state.sheets[input.targetSheetId];
  if (!sourceSheet) {
    return referenceMoveError(
      "missingSourceSheet",
      "The cut source worksheet no longer exists.",
    );
  }
  if (!targetSheet) {
    return referenceMoveError(
      "missingTargetSheet",
      "The paste target worksheet no longer exists.",
    );
  }
  if (!isValidMoveRange(input.sourceRange)) {
    return referenceMoveError(
      "invalidSourceRange",
      "The cut source range must contain finite nonnegative integer coordinates.",
    );
  }
  if (!isValidMoveCoord(input.targetStart)) {
    return referenceMoveError(
      "invalidTargetRange",
      "The paste target must contain finite nonnegative integer coordinates.",
    );
  }
  if (
    input.targetPlacement !== undefined
    && !isValidTargetPlacement(input.targetPlacement)
  ) {
    return referenceMoveError(
      "invalidMoveInput",
      "A range move target placement must be overwrite or insertCells with a down/right shift.",
    );
  }
  if (!Array.isArray(input.targetWrites)) {
    return referenceMoveError(
      "invalidTargetWrite",
      "A range move requires an array of destination writes.",
    );
  }
  if (!hasValidTargetMetadataShape(input.targetMetadataPlan)) {
    return referenceMoveError(
      "invalidTargetMetadata",
      "A range move requires a complete destination metadata plan.",
    );
  }

  const sourceBounds = normalizeBounds(input.sourceRange);
  const sourceGrid = host.getSheetGridSize(input.sourceSheetId);
  if (
    sourceBounds.bottomRight.row >= sourceGrid.rows
    || sourceBounds.bottomRight.col >= sourceGrid.cols
  ) {
    return referenceMoveError(
      "invalidSourceRange",
      "The cut source range must be contained by the current worksheet grid.",
      sourceBounds.bottomRight,
    );
  }

  const targetBounds = getTargetBounds(
    input as unknown as WorkbookRangeMoveBundleInput,
  );
  if (!isValidMoveCoord(targetBounds.bottomRight)) {
    return referenceMoveError(
      "invalidTargetRange",
      "The paste target range exceeds valid worksheet coordinates.",
      targetBounds.bottomRight,
    );
  }
  const placement = getTargetPlacement(
    input as unknown as WorkbookRangeMoveBundleInput,
  );
  if (placement.kind === "insertCells") {
    const targetGrid = host.getSheetGridSize(input.targetSheetId);
    if (
      targetBounds.bottomRight.row >= targetGrid.rows
      || targetBounds.bottomRight.col >= targetGrid.cols
    ) {
      return referenceMoveError(
        "invalidTargetRange",
        "An insert-cells target must be contained by the current worksheet grid.",
        targetBounds.bottomRight,
      );
    }
  }
  return null;
}

function toRange(bounds: RectBounds): SelectionRange {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function getInsertAffectedBounds(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
  targetBounds: RectBounds,
  placement: Extract<WorkbookRangeMoveTargetPlacement, { kind: "insertCells" }>,
): RectBounds {
  const grid = host.getSheetGridSize(input.targetSheetId);
  return placement.shift === "down"
    ? {
        topLeft: { ...targetBounds.topLeft },
        bottomRight: {
          row: grid.rows - 1,
          col: targetBounds.bottomRight.col,
        },
      }
    : {
        topLeft: { ...targetBounds.topLeft },
        bottomRight: {
          row: targetBounds.bottomRight.row,
          col: grid.cols - 1,
        },
      };
}

function getSourceBorderClearPatches(
  sheet: Worksheet,
  bounds: RectBounds,
): BorderEdgePatch[] {
  const patches: BorderEdgePatch[] = [];
  for (const [key, edgeState] of Object.entries(sheet.borderEdges)) {
    if (!isBorderEdgeKeyInBounds(key, bounds)) continue;
    const edge = parseBorderEdgeKey(key);
    if (!edge) continue;
    const normalized = normalizeBorderEdge(edgeState);
    for (const owner of ["start", "end"] as const) {
      const contribution = owner === "start" ? normalized.start : normalized.end;
      if (!contribution) continue;
      const ownerCell = getOwnerCellForBorderEdge(edge, owner);
      if (
        !ownerCell
        || ownerCell.row < bounds.topLeft.row
        || ownerCell.row > bounds.bottomRight.row
        || ownerCell.col < bounds.topLeft.col
        || ownerCell.col > bounds.bottomRight.col
      ) continue;
      patches.push({ key, owner, style: null });
    }
  }
  return patches;
}

function getTargetMergeError(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
  targetBounds: RectBounds,
): WorkbookRangeMoveBundleResult | null {
  const sheet = host.state.sheets[input.targetSheetId];
  if (!sheet) return null;
  for (const [id, merge] of Object.entries(sheet.merges)) {
    if (!doBoundsIntersect(targetBounds, normalizeBounds(merge))) continue;
    const error: WorkbookReferenceMoveError = {
      code: "mergeIntersection",
      message: "Cut cannot paste into a merged region.",
      owner: { kind: "merge", sheetId: sheet.id, id },
    };
    return { ok: false, error };
  }
  return null;
}

function getMovedPivotRangeSourceIds(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
  sourceBounds: RectBounds,
): Set<string> {
  return new Set(Object.values(host.state.pivotSources).flatMap((source) => (
    source.kind === "range"
    && source.sheetId === input.sourceSheetId
    && isBoundsContained(sourceBounds, normalizeBounds(source.range))
      ? [source.id]
      : []
  )));
}

function getAutomaticPivotSourceIds(
  host: WorkbookKernelContext,
): Set<string> {
  const referencedSourceIds = new Set(
    Object.values(host.state.pivotTables).map((pivotTable) => pivotTable.sourceId),
  );
  return new Set(Object.values(host.state.pivotSources).flatMap((source) => (
    source.refreshPolicy === "onSourceChange"
    && referencedSourceIds.has(source.id)
      ? [source.id]
      : []
  )));
}

function getFullyReplacedDestinationRuleOwners(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
  sourceBounds: RectBounds,
  targetBounds: RectBounds,
): {
  conditionalFormats: WorkbookReferenceMoveRuleOwner[];
  dataValidationRules: WorkbookReferenceMoveRuleOwner[];
} {
  const targetSheet = host.state.sheets[input.targetSheetId];
  if (!targetSheet) {
    return { conditionalFormats: [], dataValidationRules: [] };
  }
  const metadataClearBounds = input.targetMetadataPlan.targetRanges
    .map(normalizeBounds);
  const isFullyReplaced = (ranges: readonly SelectionRange[]): boolean => (
    ranges.length > 0
    && ranges.every((range) => isBoundsContained(
      targetBounds,
      normalizeBounds(range),
    ))
    && ranges.every((range) => metadataClearBounds.some((clearBounds) => (
      isBoundsContained(clearBounds, normalizeBounds(range))
    )))
    && (
      input.sourceSheetId !== input.targetSheetId
      || ranges.every((range) => !doBoundsIntersect(
        sourceBounds,
        normalizeBounds(range),
      ))
    )
  );
  const toOwner = (id: string): WorkbookReferenceMoveRuleOwner => ({
    sheetId: targetSheet.id,
    id,
  });
  return {
    conditionalFormats: (targetSheet.conditionalFormats ?? [])
      .filter((rule) => isFullyReplaced(rule.ranges))
      .map((rule) => toOwner(rule.id)),
    dataValidationRules: (targetSheet.dataValidationRules ?? [])
      .filter((rule) => isFullyReplaced(rule.ranges))
      .map((rule) => toOwner(rule.id)),
  };
}

function getInvalidTargetWriteError(
  input: WorkbookRangeMoveBundleInput,
  targetBounds: RectBounds,
): WorkbookRangeMoveBundleResult | null {
  const rowCount = targetBounds.bottomRight.row - targetBounds.topLeft.row + 1;
  const colCount = targetBounds.bottomRight.col - targetBounds.topLeft.col + 1;
  const expectedWriteCount = rowCount * colCount;
  if (
    !Number.isSafeInteger(expectedWriteCount)
    || input.targetWrites.length !== expectedWriteCount
  ) {
    return referenceMoveError(
      "invalidTargetWrite",
      "A range move requires exactly one destination write for every target cell.",
    );
  }
  const seen = new Set<string>();
  for (const candidate of input.targetWrites as readonly unknown[]) {
    if (!isWorkbookRangeMoveDestinationWrite(candidate)) {
      return referenceMoveError(
        "invalidTargetWrite",
        "A range move destination write must be a full transfer or a delete.",
      );
    }
    const write = candidate;
    const coord = { row: write.row, col: write.col };
    if (
      write.sheetId === input.targetSheetId
      && isValidMoveCoord(coord)
      && isCoordInBounds(targetBounds, coord)
      && !seen.has(`${coord.row},${coord.col}`)
    ) {
      seen.add(`${coord.row},${coord.col}`);
      continue;
    }
    const error: WorkbookReferenceMoveError = {
      code: "invalidTargetWrite",
      message: "Every range-move destination write must belong to the declared target range.",
      coord,
    };
    return { ok: false, error };
  }
  return null;
}

function getInvalidTargetMetadataError(
  input: WorkbookRangeMoveBundleInput,
  targetBounds: RectBounds,
): WorkbookRangeMoveBundleResult | null {
  const ranges = [
    ...input.targetMetadataPlan.targetRanges,
    ...input.targetMetadataPlan.conditionalFormats.flatMap((rule) => rule.ranges),
    ...input.targetMetadataPlan.dataValidationRules.flatMap((rule) => rule.ranges),
  ];
  const invalidRange = ranges.find((range) => {
    const bounds = normalizeBounds(range);
    return !isCoordInBounds(targetBounds, bounds.topLeft)
      || !isCoordInBounds(targetBounds, bounds.bottomRight);
  });
  const invalidCoord = input.targetMetadataPlan.targetCoords.find(
    (coord) => !isCoordInBounds(targetBounds, coord),
  );
  let invalidBorderOwner: CellCoord | null = null;
  let hasInvalidBorderOwner = false;
  for (const patch of input.targetMetadataPlan.borderPatches) {
    const edge = parseBorderEdgeKey(patch.key);
    const owners = edge
      ? (patch.owner ? [patch.owner] : ["start", "end"] as const)
          .flatMap((owner) => {
            const coord = getOwnerCellForBorderEdge(edge, owner);
            return coord ? [coord] : [];
          })
      : [];
    const invalidOwner = owners.find(
      (owner) => !isCoordInBounds(targetBounds, owner),
    );
    if (owners.length > 0 && !invalidOwner) continue;
    hasInvalidBorderOwner = true;
    invalidBorderOwner = invalidOwner ?? null;
    break;
  }
  if (!invalidRange && !invalidCoord && !hasInvalidBorderOwner) return null;
  const error: WorkbookReferenceMoveError = {
    code: "invalidTargetMetadata",
    message: "Every range-move metadata mutation must belong to the declared target range.",
    ...(invalidCoord
      ? { coord: { ...invalidCoord } }
      : invalidRange
        ? { coord: { ...normalizeBounds(invalidRange).topLeft } }
        : invalidBorderOwner
          ? { coord: { ...invalidBorderOwner } }
          : {}),
  };
  return { ok: false, error };
}

function rewriteTargetWrites(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
  structuralEdit?: StructuralEdit,
): WorkbookRangeMoveDestinationWrite[] {
  const sourceSheetName = host.state.sheets[input.sourceSheetId]?.name ?? "";
  const rewriteStructuralFormula = (formula: string): string => structuralEdit
    ? rewriteFormulaReferencesForStructuralEdit(
        formula,
        structuralEdit,
        sourceSheetName,
        { locale: host.locale, decimalSeparator: host.decimalSeparator },
      )
    : formula;
  const rewriteStructuralHyperlink = (
    hyperlink: CellHyperlink | undefined,
  ): CellHyperlink | undefined => {
    if (
      !structuralEdit
      || hyperlink?.kind !== "range"
      || hyperlink.sheetId !== structuralEdit.targetSheetId
    ) return hyperlink;
    const range = transformRangeForStructuralEdit(hyperlink.range, structuralEdit);
    return range
      ? {
          ...hyperlink,
          range: {
            start: { ...range.start },
            end: { ...range.end },
            ...(hyperlink.range.sheet !== undefined
              ? { sheet: hyperlink.range.sheet }
              : {}),
          },
        }
      : undefined;
  };
  return input.targetWrites.map((write) => {
    if (write.kind !== "transfer") return { ...write };
    const payload = cloneWorkbookCellTransferPayload(write.payload);
    const fields = rewriteWorkbookCellReferenceFieldsForMove(
      host.state,
      input,
      {
        input: rewriteStructuralFormula(write.input ?? payload.input),
        hyperlink: rewriteStructuralHyperlink(payload.hyperlink),
      },
      {
        referenceHostSheetId: input.sourceSheetId,
        outputHostSheetId: input.targetSheetId,
        functionRegistry: host.formulaFunctionRegistry,
        workbookName: host.workbookName,
      },
    );
    payload.input = fields.input;
    if (fields.hyperlink === undefined) {
      delete payload.hyperlink;
    } else {
      payload.hyperlink = fields.hyperlink;
    }
    if (write.materialization) {
      return {
        ...write,
        formulaMode: undefined,
        input: fields.input,
        materialization: cloneWorkbookCellMaterialization(write.materialization),
        payload,
      };
    }
    return { ...write, input: fields.input, payload };
  });
}

function rewriteTargetMetadata(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
  structuralEdit?: StructuralEdit,
): WorkbookRangeMoveBundleInput["targetMetadataPlan"] {
  const hosts = {
    referenceHostSheetId: input.sourceSheetId,
    outputHostSheetId: input.targetSheetId,
    functionRegistry: host.formulaFunctionRegistry,
    workbookName: host.workbookName,
  };
  const sourceSheetName = host.state.sheets[input.sourceSheetId]?.name ?? "";
  const rewriteStructuralFormula = (formula: string): string => structuralEdit
    ? rewriteFormulaReferencesForStructuralEdit(
        formula,
        structuralEdit,
        sourceSheetName,
        { locale: host.locale, decimalSeparator: host.decimalSeparator },
      )
    : formula;
  const rewriteConditionalFormatForStructure = (
    rule: ConditionalFormatRule,
  ): ConditionalFormatRule => structuralEdit
    ? {
        ...rule,
        condition: rewriteConditionalFormatConditionFormulas(
          rule.condition,
          rewriteStructuralFormula,
        ),
      }
    : rule;
  const rewriteDataValidationForStructure = (
    rule: DataValidationRule,
  ): DataValidationRule => {
    if (!structuralEdit) return rule;
    const condition = rewriteDataValidationConditionFormulas(
      rule.condition,
      rewriteStructuralFormula,
    );
    if (
      condition.kind !== "list"
      || condition.source.kind !== "range"
      || condition.source.sheetId !== structuralEdit.targetSheetId
      || condition.source.broken
    ) return { ...rule, condition };
    const range = transformRangeForStructuralEdit(
      condition.source.range,
      structuralEdit,
    );
    return {
      ...rule,
      condition: {
        ...condition,
        source: range
          ? {
              ...condition.source,
              range: {
                start: { ...range.start },
                end: { ...range.end },
              },
            }
          : {
              ...condition.source,
              broken: { code: "deletedRange" },
            },
      },
    };
  };
  return {
    borderPatches: input.targetMetadataPlan.borderPatches.map((patch) => ({
      ...patch,
      style: patch.style ? { ...patch.style } : null,
    })),
    conditionalFormats: cloneConditionalFormatRules(
      input.targetMetadataPlan.conditionalFormats,
    ).map(rewriteConditionalFormatForStructure)
      .map((rule) => rewriteWorkbookConditionalFormatRuleFormulasForMove(
        host.state,
        input,
        rule,
        hosts,
      )),
    dataValidationRules: (cloneDataValidationRules(
      input.targetMetadataPlan.dataValidationRules,
    ) ?? []).map(rewriteDataValidationForStructure)
      .map((rule) => rewriteWorkbookDataValidationRuleReferencesForMove(
        host.state,
        input,
        rule,
        hosts,
      )),
    targetCoords: input.targetMetadataPlan.targetCoords.map((coord) => ({ ...coord })),
    targetRanges: input.targetMetadataPlan.targetRanges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
  };
}

function preflightTargetFormulaHosts(
  host: WorkbookKernelContext,
  input: WorkbookRangeMoveBundleInput,
): WorkbookRangeMoveBundleResult | null {
  const hosts = {
    referenceHostSheetId: input.sourceSheetId,
    outputHostSheetId: input.targetSheetId,
    functionRegistry: host.formulaFunctionRegistry,
    workbookName: host.workbookName,
  };
  for (const write of input.targetWrites) {
    if (write.kind !== "transfer") continue;
    const result = preflightWorkbookCellFormulaForMove(
      host.state,
      { input: write.input ?? write.payload.input },
      hosts,
    );
    if (!result.ok) return result;
  }
  for (const rule of input.targetMetadataPlan.conditionalFormats) {
    const result = preflightWorkbookConditionalFormatRuleFormulasForMove(
      host.state,
      rule,
      hosts,
    );
    if (!result.ok) return result;
  }
  for (const rule of input.targetMetadataPlan.dataValidationRules) {
    const result = preflightWorkbookDataValidationRuleFormulasForMove(
      host.state,
      rule,
      hosts,
    );
    if (!result.ok) return result;
  }
  return null;
}

interface DeferredPublicationState {
  listeners: Set<Listener>;
  persistence: PersistenceAdapter | null;
  runtimeRevision: number;
  sheetCounter: number;
  tableCounter: number;
  nextBorderWriteOrder: number;
  conditionalFormatCounter: number;
  dataValidationCounter: number;
  sheetObjectCounter: number;
}

function beginDeferredPublication(
  host: WorkbookKernelContext,
): DeferredPublicationState {
  const previous = {
    listeners: host.listeners,
    persistence: host.persistence,
    runtimeRevision: host.runtimeRevision,
    sheetCounter: host.sheetCounter,
    tableCounter: host.tableCounter,
    nextBorderWriteOrder: host.nextBorderWriteOrder,
    conditionalFormatCounter: host.conditionalFormatCounter,
    dataValidationCounter: host.dataValidationCounter,
    sheetObjectCounter: host.sheetObjectCounter,
  };
  host.listeners = new Set();
  host.persistence = null;
  return previous;
}

function restorePublicationHosts(
  host: WorkbookKernelContext,
  previous: DeferredPublicationState,
): void {
  host.listeners = previous.listeners;
  host.persistence = previous.persistence;
  host.runtimeRevision = previous.runtimeRevision;
}

function restoreRejectedMove(
  host: WorkbookKernelContext,
  snapshot: ReturnType<typeof cloneDocument>,
  pivotSnapshot: ReturnType<WorkbookKernelContext["pivotOrchestrator"]["createRuntimeSnapshot"]>,
  previous: DeferredPublicationState,
): void {
  const restored = cloneDocument(snapshot);
  host.state = {
    ...restored,
    pivotSources: restored.pivotSources ?? {},
    pivotTables: restored.pivotTables ?? {},
    sheetObjects: restored.sheetObjects ?? {},
  };
  host.sheetCounter = previous.sheetCounter;
  host.tableCounter = previous.tableCounter;
  host.nextBorderWriteOrder = previous.nextBorderWriteOrder;
  host.conditionalFormatCounter = previous.conditionalFormatCounter;
  host.dataValidationCounter = previous.dataValidationCounter;
  host.sheetObjectCounter = previous.sheetObjectCounter;
  // Rebuild runtime-only plans against the restored document without
  // recalculating its snapshotted values. Recalculation would make volatile
  // formulas observably change during a rejected, unpublished command.
  host.rebuildFormulaPlan(host.state);
  host.pivotOrchestrator.restoreRuntimeSnapshot(pivotSnapshot);
  restorePublicationHosts(host, previous);
}

export const rangeMoveMethods = {
  moveRangeBundle(
    this: WorkbookKernelContext,
    input: WorkbookRangeMoveBundleInput,
  ): WorkbookRangeMoveBundleResult {
    const invalidMoveInput = getInvalidMoveInputError(this, input);
    if (invalidMoveInput) return invalidMoveInput;
    const sourceBounds = normalizeBounds(input.sourceRange);
    const targetBounds = getTargetBounds(input);
    const placement = getTargetPlacement(input);
    const invalidTargetWrite = getInvalidTargetWriteError(input, targetBounds);
    if (invalidTargetWrite) return invalidTargetWrite;
    const invalidTargetMetadata = getInvalidTargetMetadataError(input, targetBounds);
    if (invalidTargetMetadata) return invalidTargetMetadata;

    let structuralEdit: StructuralEdit | undefined;
    if (placement.kind === "insertCells") {
      const affectedBounds = getInsertAffectedBounds(
        this,
        input,
        targetBounds,
        placement,
      );
      if (
        input.sourceSheetId === input.targetSheetId
        && doBoundsIntersect(sourceBounds, affectedBounds)
      ) {
        return referenceMoveError(
          "sourceIntersectsInsertLane",
          "Cut cannot insert cells when its source intersects the shifted target lane.",
        );
      }
      structuralEdit = this.createCellShiftStructuralEdit(
        input.targetSheetId,
        toRange(targetBounds),
        "insert",
        placement.shift,
      ) ?? undefined;
      if (!structuralEdit || !this.canApplyCellShiftStructuralEdit(structuralEdit)) {
        return referenceMoveError(
          "insertShiftConflict",
          "The target lane cannot be shifted without splitting a protected workbook structure.",
        );
      }
    }

    let targetWrites: WorkbookRangeMoveDestinationWrite[];
    try {
      targetWrites = rewriteTargetWrites(this, input, structuralEdit);
    } catch {
      return referenceMoveError(
        "invalidTargetWrite",
        "A range move destination transfer contains malformed nested data.",
      );
    }
    let targetMetadataPlan: WorkbookRangeMoveBundleInput["targetMetadataPlan"];
    try {
      targetMetadataPlan = rewriteTargetMetadata(this, input, structuralEdit);
    } catch {
      return referenceMoveError(
        "invalidTargetMetadata",
        "A range move destination metadata plan contains malformed nested data.",
      );
    }
    if (
      placement.kind === "overwrite"
      &&
      input.sourceSheetId === input.targetSheetId
      && sourceBounds.topLeft.row === input.targetStart.row
      && sourceBounds.topLeft.col === input.targetStart.col
    ) {
      return { ok: true, changed: false };
    }
    const transformedTargetInput: WorkbookRangeMoveBundleInput = {
      ...input,
      targetWrites,
      targetMetadataPlan,
    };
    const targetFormulaHostError = preflightTargetFormulaHosts(
      this,
      transformedTargetInput,
    );
    if (targetFormulaHostError) return targetFormulaHostError;

    const snapshot = cloneDocument(this.state);
    const pivotSnapshot = this.pivotOrchestrator.createRuntimeSnapshot();
    const publication = beginDeferredPublication(this);

    let committedResult: Extract<CellWriteResult, { ok: true }> | null = null;
    try {
      if (
        structuralEdit
        && !this.applyCellShiftStructuralEdit(
          structuralEdit,
          { refreshAutomaticPivotSources: false },
        )
      ) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return referenceMoveError(
          "insertShiftConflict",
          "The target lane cannot be shifted without splitting a protected workbook structure.",
        );
      }

      const replacedRuleOwners = placement.kind === "overwrite"
        ? getFullyReplacedDestinationRuleOwners(
            this,
            input,
            sourceBounds,
            targetBounds,
          )
        : { conditionalFormats: [], dataValidationRules: [] };
      const referenceMoveOptions = {
        skipCellOwnerRanges: placement.kind === "overwrite"
          ? [{ sheetId: input.targetSheetId, range: toRange(targetBounds) }]
          : [],
        skipConditionalFormatOwners: replacedRuleOwners.conditionalFormats,
        skipDataValidationOwners: replacedRuleOwners.dataValidationRules,
        functionRegistry: this.formulaFunctionRegistry,
        workbookName: this.workbookName,
      };
      const referencePreflight = preflightWorkbookReferenceMove(
        this.state,
        input,
        referenceMoveOptions,
      );
      if (!referencePreflight.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return referencePreflight;
      }
      const targetMergeError = getTargetMergeError(this, input, targetBounds);
      if (targetMergeError) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return targetMergeError;
      }

      const sourceSheet = this.state.sheets[input.sourceSheetId]!;
      const sourceCoords = enumerateBounds(sourceBounds);
      const targetCoords = enumerateBounds(targetBounds);
      const sourceBorderPatches = getSourceBorderClearPatches(
        sourceSheet,
        sourceBounds,
      );
      const sourcePreflight = this.preflightRangeBundleClear(
        input.sourceSheetId,
        sourceCoords,
        sourceBorderPatches,
      );
      if (!sourcePreflight.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return sourcePreflight;
      }
      const targetPreflight = this.preflightRangeBundleClear(
        input.targetSheetId,
        targetCoords,
        targetMetadataPlan.borderPatches,
      );
      if (!targetPreflight.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return targetPreflight;
      }

      const movedPivotRangeSourceIds = getMovedPivotRangeSourceIds(
        this,
        input,
        sourceBounds,
      );
      const automaticPivotSourceIds = getAutomaticPivotSourceIds(this);
      const structuralPivotSourceIds = structuralEdit
        ? new Set(Object.keys(this.state.pivotSources))
        : new Set<string>();
      const semanticPivotSourceIds = new Set([
        ...automaticPivotSourceIds,
        ...movedPivotRangeSourceIds,
        ...structuralPivotSourceIds,
      ]);
      const reboundPivotSourceIds = new Set([
        ...movedPivotRangeSourceIds,
        ...structuralPivotSourceIds,
      ]);

      const sourceResult = this.clearRangeBundle(
        input.sourceSheetId,
        sourceCoords,
        [toRange(sourceBounds)],
        sourceBorderPatches,
        {
          formulaPlan: "rebuild",
          refreshAutomaticPivotSources: false,
        },
      );
      if (!sourceResult.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return sourceResult;
      }

      // Source range stores must clip/reanchor before their surviving formulas
      // are rewritten. The target payload is still detached here, so an
      // overlapping same-sheet move cannot rewrite its links a second time.
      const rewriteResult = rewriteWorkbookReferencesForMove(
        this.state,
        input,
        referenceMoveOptions,
      );
      if (!rewriteResult.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return rewriteResult;
      }

      const targetResult = this.writeRangeFill(
        input.targetSheetId,
        targetWrites,
        targetMetadataPlan,
        {
          formulaPlan: "rebuild",
          refreshAutomaticPivotSources: false,
        },
      );
      if (!targetResult.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return targetResult;
      }
      this.ensureSheetGridSize(
        input.targetSheetId,
        targetBounds.bottomRight.row + 1,
        targetBounds.bottomRight.col + 1,
      );
      const pivotRuntimeSync = semanticPivotSourceIds.size > 0
        ? this.pivotOrchestrator.synchronizeRangeMoveSourceRuntime(
            semanticPivotSourceIds,
            reboundPivotSourceIds,
          )
        : { ok: true as const };
      if (!pivotRuntimeSync.ok) {
        const changedPivotSource = this.state.pivotSources[pivotRuntimeSync.sourceId];
        const changedPivotSheetId = changedPivotSource?.kind === "range"
          ? changedPivotSource.sheetId
          : changedPivotSource?.kind === "table"
            ? this.state.tables[changedPivotSource.tableId]?.sheetId
            : undefined;
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return {
          ok: false,
          error: {
            code: "pivotRefreshRequired",
            message: "The move changes a Pivot source and requires an explicit refresh.",
            owner: {
              kind: "pivotSource",
              sheetId: changedPivotSheetId ?? input.targetSheetId,
              id: pivotRuntimeSync.sourceId,
            },
          },
        };
      }
      committedResult = targetResult;
    } catch (cause) {
      restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
      throw cause;
    }

    restorePublicationHosts(this, publication);
    try {
      // Persistence is the last fallible publication step that can still be
      // rolled back without any subscriber having observed the new document.
      this.persistState();
    } catch (cause) {
      restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
      throw cause;
    }

    // Listener failures must not roll a durable commit back behind observers.
    this.notify();
    return committedResult?.warnings?.length
      ? { ok: true, warnings: committedResult.warnings }
      : committedResult?.warning
        ? { ok: true, warning: committedResult.warning }
        : { ok: true };
  },
};

export type RangeMoveMethods = typeof rangeMoveMethods;
