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
  CellCommentThread,
  CellHyperlink,
  ConditionalFormatRule,
  DataValidationRule,
  SelectionRange,
  ThreadedCommentPerson,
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
import type { WorkbookRangeFillMetadataPlan } from "./fill";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import type {
  WorkbookRangeBundleDestinationWrite,
  WorkbookRangeDeleteCellsInput,
  WorkbookRangeDeleteCellsResult,
  WorkbookRangeMoveDestinationWrite,
  WorkbookRangeMoveBundleInput,
  WorkbookRangeMoveBundleResult,
  WorkbookRangeMoveTargetPlacement,
  WorkbookRangePlacementBundleInput,
  WorkbookRangePlacementBundleResult,
} from "./range-move-bundle";
import {
  isWorkbookRangeBundleDestinationWrite,
} from "./range-move-bundle";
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
import { normalizeThreadedCommentUuid } from "./threaded-comments";
import type {
  CellWriteResult,
  BorderEdgePatch,
  Listener,
  PersistenceAdapter,
  WorkbookFillResult,
  WorkbookReferenceMoveError,
} from "./workbook-kernel-shared";
import {
  renameSheetRefsInFormula,
  translateFormulaReferences,
} from "@msheet/formula-language";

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
  try {
    return typeof value === "object" && value !== null && !Array.isArray(value);
  } catch {
    return false;
  }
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

interface WorkbookRangeTargetBundleInput {
  sourceRange: SelectionRange;
  targetSheetId: string;
  targetStart: CellCoord;
  targetWrites: readonly WorkbookRangeBundleDestinationWrite[];
  targetMetadataPlan: WorkbookRangeFillMetadataPlan;
}

type PlacementInputSnapshot =
  | { ok: true; input: WorkbookRangePlacementBundleInput }
  | { ok: false; error: WorkbookRangePlacementBundleResult };

function snapshotPlacementCoord(value: unknown): unknown {
  if (!isRecord(value)) return value;
  return { row: value.row, col: value.col };
}

function snapshotPlacementRange(value: unknown): unknown {
  if (!isRecord(value)) return value;
  return {
    start: snapshotPlacementCoord(value.start),
    end: snapshotPlacementCoord(value.end),
  };
}

function rangeDeleteError(
  code: Extract<WorkbookRangeDeleteCellsResult, { ok: false }>["error"]["code"],
  message: string,
): WorkbookRangeDeleteCellsResult {
  return { ok: false, error: { code, message } };
}

function snapshotRangeDeleteInput(
  input: unknown,
): WorkbookRangeDeleteCellsResult | WorkbookRangeDeleteCellsInput {
  if (!isRecord(input)) {
    return rangeDeleteError(
      "invalidDeleteInput",
      "Deleting cells requires a complete object input.",
    );
  }
  let keys: string[];
  try {
    keys = Object.keys(input);
  } catch {
    return rangeDeleteError(
      "invalidDeleteInput",
      "Deleting cells requires a readable object input.",
    );
  }
  const allowedKeys = new Set(["sheetId", "range", "shift"]);
  if (
    keys.length !== allowedKeys.size
    || keys.some((key) => !allowedKeys.has(key))
  ) {
    return rangeDeleteError(
      "invalidDeleteInput",
      "Deleting cells requires exactly one worksheet, range, and shift direction.",
    );
  }

  let sheetId: unknown;
  let shift: unknown;
  try {
    sheetId = input.sheetId;
    shift = input.shift;
  } catch {
    return rangeDeleteError(
      "invalidDeleteInput",
      "The delete-cells worksheet and shift direction must be readable.",
    );
  }
  let range: unknown;
  try {
    range = snapshotPlacementRange(input.range);
  } catch {
    return rangeDeleteError(
      "invalidTargetRange",
      "The delete-cells range must be readable.",
    );
  }
  return { sheetId, range, shift } as WorkbookRangeDeleteCellsInput;
}

function getInvalidRangeDeleteInputError(
  host: WorkbookKernelContext,
  input: WorkbookRangeDeleteCellsInput,
): WorkbookRangeDeleteCellsResult | null {
  if (
    typeof input.sheetId !== "string"
    || (input.shift !== "up" && input.shift !== "left")
  ) {
    return rangeDeleteError(
      "invalidDeleteInput",
      "Deleting cells requires a worksheet id and an up/left shift direction.",
    );
  }
  if (!Object.prototype.hasOwnProperty.call(host.state.sheets, input.sheetId)) {
    return rangeDeleteError(
      "missingTargetSheet",
      "The delete-cells worksheet no longer exists.",
    );
  }
  if (!isValidMoveRange(input.range)) {
    return rangeDeleteError(
      "invalidTargetRange",
      "The delete-cells range must contain finite nonnegative integer coordinates.",
    );
  }
  const bounds = normalizeBounds(input.range);
  const grid = host.getSheetGridSize(input.sheetId);
  if (
    bounds.bottomRight.row >= grid.rows
    || bounds.bottomRight.col >= grid.cols
  ) {
    return rangeDeleteError(
      "invalidTargetRange",
      "The delete-cells range must be contained by the current worksheet grid.",
    );
  }
  return null;
}

/**
 * Reads the public placement envelope exactly once before any mutation can
 * begin. Keeping the rest of the command on plain outer objects prevents a
 * hostile accessor from changing meaning between validation and execution.
 * Rich write/metadata payloads remain detached values and are guarded by the
 * existing target validators and preparation catches below.
 */
function snapshotPlacementInput(input: unknown): PlacementInputSnapshot {
  if (!isRecord(input)) {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires a complete object input.",
      ),
    };
  }

  const allowedKeys = new Set([
    "referenceOrigin",
    "targetSheetId",
    "targetStart",
    "targetWrites",
    "targetMetadataPlan",
    "targetPlacement",
  ]);
  let keys: string[];
  try {
    keys = Object.keys(input);
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires a readable object input.",
      ),
    };
  }
  if (
    keys.length !== allowedKeys.size
    || keys.some((key) => !allowedKeys.has(key))
  ) {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires one reference origin and one target bundle.",
      ),
    };
  }

  let referenceOriginValue: unknown;
  let targetSheetId: unknown;
  try {
    referenceOriginValue = input.referenceOrigin;
    targetSheetId = input.targetSheetId;
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires a readable reference origin and target worksheet id.",
      ),
    };
  }
  if (!isRecord(referenceOriginValue)) {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires one reference origin and one target bundle.",
      ),
    };
  }

  const allowedReferenceOriginKeys = new Set([
    "sheetName",
    "authoredSheetName",
    "range",
  ]);
  let referenceOriginKeys: string[];
  let sheetName: unknown;
  let authoredSheetName: unknown;
  try {
    referenceOriginKeys = Object.keys(referenceOriginValue);
    sheetName = referenceOriginValue.sheetName;
    authoredSheetName = referenceOriginValue.authoredSheetName;
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires a readable captured reference host.",
      ),
    };
  }
  if (
    referenceOriginKeys.length < 2
    || referenceOriginKeys.length > 3
    || referenceOriginKeys.some((key) => !allowedReferenceOriginKeys.has(key))
    || !referenceOriginKeys.includes("sheetName")
    || !referenceOriginKeys.includes("range")
  ) {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "A range placement requires one reference origin and one target bundle.",
      ),
    };
  }

  let range: unknown;
  try {
    range = snapshotPlacementRange(referenceOriginValue.range);
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidSourceRange",
        "The placement reference-origin range must be readable.",
      ),
    };
  }

  let targetStart: unknown;
  try {
    targetStart = snapshotPlacementCoord(input.targetStart);
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidTargetRange",
        "The placement target must be readable.",
      ),
    };
  }

  let targetWrites: unknown;
  try {
    targetWrites = input.targetWrites;
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidTargetWrite",
        "The range placement destination writes must be readable.",
      ),
    };
  }

  let targetMetadataPlan: unknown;
  try {
    targetMetadataPlan = input.targetMetadataPlan;
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidTargetMetadata",
        "The range placement destination metadata must be readable.",
      ),
    };
  }

  let targetPlacementValue: unknown;
  let targetPlacement: unknown;
  try {
    targetPlacementValue = input.targetPlacement;
    if (isRecord(targetPlacementValue)) {
      const placementKeys = Object.keys(targetPlacementValue);
      if (
        placementKeys.length !== 2
        || !placementKeys.includes("kind")
        || !placementKeys.includes("shift")
      ) {
        return {
          ok: false,
          error: referenceMoveError(
            "invalidPlacementInput",
            "A detached range placement currently requires insertCells with a down/right shift.",
          ),
        };
      }
      targetPlacement = {
        kind: targetPlacementValue.kind,
        shift: targetPlacementValue.shift,
      };
    } else {
      targetPlacement = targetPlacementValue;
    }
  } catch {
    return {
      ok: false,
      error: referenceMoveError(
        "invalidPlacementInput",
        "The range placement mode must be readable.",
      ),
    };
  }

  return {
    ok: true,
    input: {
      referenceOrigin: {
        sheetName,
        ...(authoredSheetName === undefined ? {} : { authoredSheetName }),
        range,
      },
      targetSheetId,
      targetStart,
      targetWrites,
      targetMetadataPlan,
      targetPlacement,
    } as WorkbookRangePlacementBundleInput,
  };
}

function getTargetBounds(input: WorkbookRangeTargetBundleInput): RectBounds {
  const source = normalizeBounds(input.sourceRange);
  return {
    topLeft: { ...input.targetStart },
    bottomRight: {
      row: input.targetStart.row + source.bottomRight.row - source.topLeft.row,
      col: input.targetStart.col + source.bottomRight.col - source.topLeft.col,
    },
  };
}

function getPlacementTargetBundleInput(
  input: WorkbookRangePlacementBundleInput,
): WorkbookRangeTargetBundleInput {
  return {
    sourceRange: input.referenceOrigin.range,
    targetSheetId: input.targetSheetId,
    targetStart: input.targetStart,
    targetWrites: input.targetWrites,
    targetMetadataPlan: input.targetMetadataPlan,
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

function getInvalidPlacementInputError(
  host: WorkbookKernelContext,
  input: unknown,
): WorkbookRangePlacementBundleResult | null {
  if (!isRecord(input)) {
    return referenceMoveError(
      "invalidPlacementInput",
      "A range placement requires a complete object input.",
    );
  }
  const allowedKeys = new Set([
    "referenceOrigin",
    "targetSheetId",
    "targetStart",
    "targetWrites",
    "targetMetadataPlan",
    "targetPlacement",
  ]);
  const allowedReferenceOriginKeys = new Set([
    "sheetName",
    "authoredSheetName",
    "range",
  ]);
  const referenceOriginKeys = isRecord(input.referenceOrigin)
    ? Object.keys(input.referenceOrigin)
    : [];
  if (
    Object.keys(input).length !== allowedKeys.size
    || Object.keys(input).some((key) => !allowedKeys.has(key))
    || !isRecord(input.referenceOrigin)
    || referenceOriginKeys.length < 2
    || referenceOriginKeys.length > 3
    || referenceOriginKeys.some((key) => !allowedReferenceOriginKeys.has(key))
    || !("sheetName" in input.referenceOrigin)
    || !("range" in input.referenceOrigin)
  ) {
    return referenceMoveError(
      "invalidPlacementInput",
      "A range placement requires one reference origin and one target bundle.",
    );
  }
  const referenceOrigin = input.referenceOrigin;
  if (
    typeof referenceOrigin.sheetName !== "string"
    || referenceOrigin.sheetName.trim() === ""
    || (
      referenceOrigin.authoredSheetName !== undefined
      && (
        typeof referenceOrigin.authoredSheetName !== "string"
        || referenceOrigin.authoredSheetName.trim() === ""
      )
    )
    || typeof input.targetSheetId !== "string"
  ) {
    return referenceMoveError(
      "invalidPlacementInput",
      "A range placement requires a captured reference host name and target worksheet id.",
    );
  }
  if (!host.state.sheets[input.targetSheetId]) {
    return referenceMoveError(
      "missingTargetSheet",
      "The placement target worksheet no longer exists.",
    );
  }
  if (!isValidMoveRange(referenceOrigin.range)) {
    return referenceMoveError(
      "invalidSourceRange",
      "The placement reference-origin range must contain finite nonnegative integer coordinates.",
    );
  }
  if (!isValidMoveCoord(input.targetStart)) {
    return referenceMoveError(
      "invalidTargetRange",
      "The placement target must contain finite nonnegative integer coordinates.",
    );
  }
  if (
    !isValidTargetPlacement(input.targetPlacement)
    || input.targetPlacement.kind !== "insertCells"
  ) {
    return referenceMoveError(
      "invalidPlacementInput",
      "A detached range placement currently requires insertCells with a down/right shift.",
    );
  }
  let hasTargetWrites: boolean;
  try {
    hasTargetWrites = Array.isArray(input.targetWrites);
  } catch {
    return referenceMoveError(
      "invalidTargetWrite",
      "A range placement requires readable destination writes.",
    );
  }
  if (!hasTargetWrites) {
    return referenceMoveError(
      "invalidTargetWrite",
      "A range placement requires an array of destination writes.",
    );
  }
  let hasTargetMetadata: boolean;
  try {
    hasTargetMetadata = hasValidTargetMetadataShape(input.targetMetadataPlan);
  } catch {
    return referenceMoveError(
      "invalidTargetMetadata",
      "A range placement requires readable destination metadata.",
    );
  }
  if (!hasTargetMetadata) {
    return referenceMoveError(
      "invalidTargetMetadata",
      "A range placement requires a complete destination metadata plan.",
    );
  }

  const targetInput = getPlacementTargetBundleInput(
    input as unknown as WorkbookRangePlacementBundleInput,
  );
  const targetBounds = getTargetBounds(targetInput);
  if (!isValidMoveCoord(targetBounds.bottomRight)) {
    return referenceMoveError(
      "invalidTargetRange",
      "The placement target range exceeds valid worksheet coordinates.",
      targetBounds.bottomRight,
    );
  }
  const targetGrid = host.getSheetGridSize(input.targetSheetId);
  if (
    targetBounds.bottomRight.row >= targetGrid.rows
    || targetBounds.bottomRight.col >= targetGrid.cols
  ) {
    return referenceMoveError(
      "invalidTargetRange",
      "An insert-cells placement target must be contained by the worksheet grid.",
      targetBounds.bottomRight,
    );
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
  input: Pick<WorkbookRangeTargetBundleInput, "targetSheetId">,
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
  input: Pick<WorkbookRangeTargetBundleInput, "targetSheetId">,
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
  input: WorkbookRangeTargetBundleInput,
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
    if (!isWorkbookRangeBundleDestinationWrite(candidate)) {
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
  input: WorkbookRangeTargetBundleInput,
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

function rewriteHyperlinkForStructuralEdit(
  hyperlink: CellHyperlink | undefined,
  structuralEdit: StructuralEdit | undefined,
): CellHyperlink | undefined {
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
}

interface PlacementThreadIdentityRegistry {
  allocateId(): string;
  resolvePersonId(person: ThreadedCommentPerson): string;
}

function areThreadedCommentPersonsEqual(
  left: ThreadedCommentPerson,
  right: ThreadedCommentPerson,
): boolean {
  return left.displayName === right.displayName
    && left.userId === right.userId
    && left.providerId === right.providerId;
}

function getThreadedCommentPersonSemanticKey(person: ThreadedCommentPerson): string {
  return JSON.stringify([
    person.id,
    person.displayName,
    person.userId ?? null,
    person.providerId ?? null,
  ]);
}

function createPlacementThreadIdentityRegistry(
  host: WorkbookKernelContext,
): PlacementThreadIdentityRegistry {
  const usedIds = new Set<string>();
  const personsById = new Map<string, ThreadedCommentPerson[]>();
  for (const sheet of Object.values(host.state.sheets)) {
    for (const cell of Object.values(sheet.cells)) {
      for (const person of cell.commentThread?.persons ?? []) {
        const personId = normalizeThreadedCommentUuid(person.id);
        if (!personId) continue;
        usedIds.add(personId);
        const candidates = personsById.get(personId) ?? [];
        candidates.push({ ...person, id: personId });
        personsById.set(personId, candidates);
      }
      for (const comment of cell.commentThread?.comments ?? []) {
        const commentId = normalizeThreadedCommentUuid(comment.id);
        if (commentId) usedIds.add(commentId);
        for (const mention of comment.mentions ?? []) {
          const mentionId = normalizeThreadedCommentUuid(mention.id);
          if (mentionId) usedIds.add(mentionId);
        }
      }
    }
  }

  let candidate = 1n;
  const allocateId = (): string => {
    while (candidate <= 0xffffffffffffn) {
      const id = `00000000-0000-4000-8000-${candidate.toString(16).padStart(12, "0")}`;
      candidate += 1n;
      if (usedIds.has(id)) continue;
      usedIds.add(id);
      return id;
    }
    throw new Error("The workbook has exhausted detached threaded-comment identities.");
  };
  const resolvedPersonIds = new Map<string, string>();
  return {
    allocateId,
    resolvePersonId: (person) => {
      const sourceId = normalizeThreadedCommentUuid(person.id);
      if (!sourceId) {
        throw new Error("A detached threaded comment has an invalid participant identity.");
      }
      const semanticKey = getThreadedCommentPersonSemanticKey({
        ...person,
        id: sourceId,
      });
      const resolved = resolvedPersonIds.get(semanticKey);
      if (resolved) return resolved;

      const existing = personsById.get(sourceId) ?? [];
      const nextId = existing.length === 0
        || existing.every((candidatePerson) => (
          areThreadedCommentPersonsEqual(candidatePerson, person)
        ))
        ? sourceId
        : allocateId();
      resolvedPersonIds.set(semanticKey, nextId);
      const candidates = personsById.get(nextId) ?? [];
      candidates.push({ ...person, id: nextId });
      personsById.set(nextId, candidates);
      usedIds.add(nextId);
      return nextId;
    },
  };
}

function rebasePlacementCommentThread(
  thread: CellCommentThread,
  identities: PlacementThreadIdentityRegistry,
): CellCommentThread {
  const personIds = new Map<string, string>();
  const persons = thread.persons.map((person) => {
    const id = identities.resolvePersonId(person);
    personIds.set(person.id, id);
    return { ...person, id };
  });
  const commentIds = new Map<string, string>();
  for (const comment of thread.comments) {
    commentIds.set(comment.id, identities.allocateId());
  }
  return {
    persons,
    comments: thread.comments.map((comment) => {
      const id = commentIds.get(comment.id);
      const parentId = comment.parentId
        ? commentIds.get(comment.parentId)
        : undefined;
      const personId = personIds.get(comment.personId);
      if (!id || !personId || (comment.parentId && !parentId)) {
        throw new Error("A detached threaded comment has invalid reply topology.");
      }
      return {
        ...comment,
        id,
        personId,
        ...(parentId ? { parentId } : {}),
        ...(comment.mentions
          ? {
              mentions: comment.mentions.map((mention) => {
                const mentionPersonId = personIds.get(mention.personId);
                if (!mentionPersonId) {
                  throw new Error(
                    "A detached threaded-comment mention has a missing participant.",
                  );
                }
                return {
                  ...mention,
                  id: identities.allocateId(),
                  personId: mentionPersonId,
                };
              }),
            }
          : {}),
      };
    }),
  };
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
  return input.targetWrites.map((write) => {
    if (write.kind !== "transfer") return { ...write };
    const payload = cloneWorkbookCellTransferPayload(write.payload);
    const fields = rewriteWorkbookCellReferenceFieldsForMove(
      host.state,
      input,
      {
        input: rewriteStructuralFormula(write.input ?? payload.input),
        hyperlink: rewriteHyperlinkForStructuralEdit(payload.hyperlink, structuralEdit),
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

function preparePlacementTargetWrites(
  host: WorkbookKernelContext,
  input: WorkbookRangePlacementBundleInput,
  structuralEdit: StructuralEdit,
): WorkbookRangeBundleDestinationWrite[] {
  const sourceSheetName = input.referenceOrigin.sheetName;
  const authoredSheetName = input.referenceOrigin.authoredSheetName
    ?? sourceSheetName;
  const sourceBounds = normalizeBounds(input.referenceOrigin.range);
  const rowOffset = input.targetStart.row - sourceBounds.topLeft.row;
  const colOffset = input.targetStart.col - sourceBounds.topLeft.col;
  let threadIdentities: PlacementThreadIdentityRegistry | null = null;
  const prepareFormula = (formula: string): string => translateFormulaReferences(
    rewriteFormulaReferencesForStructuralEdit(
      authoredSheetName === sourceSheetName
        ? formula
        : renameSheetRefsInFormula(
            formula,
            authoredSheetName,
            sourceSheetName,
            { locale: host.locale, decimalSeparator: host.decimalSeparator },
          ),
      structuralEdit,
      sourceSheetName,
      { locale: host.locale, decimalSeparator: host.decimalSeparator },
    ),
    rowOffset,
    colOffset,
  );

  return input.targetWrites.map((write) => {
    if (write.kind !== "transfer") return { ...write };
    const payload = cloneWorkbookCellTransferPayload(write.payload);
    const inputFormula = write.input ?? payload.input;
    const preparedInput = prepareFormula(inputFormula);
    const hyperlink = rewriteHyperlinkForStructuralEdit(
      payload.hyperlink,
      structuralEdit,
    );
    if (payload.commentThread) {
      threadIdentities ??= createPlacementThreadIdentityRegistry(host);
      payload.commentThread = rebasePlacementCommentThread(
        payload.commentThread,
        threadIdentities,
      );
    }
    payload.input = preparedInput;
    if (hyperlink === undefined) {
      delete payload.hyperlink;
    } else {
      payload.hyperlink = hyperlink;
    }
    if (write.materialization) {
      return {
        ...write,
        formulaMode: undefined,
        input: preparedInput,
        materialization: cloneWorkbookCellMaterialization(write.materialization),
        payload,
      };
    }
    return { ...write, input: preparedInput, payload };
  });
}

function preparePlacementTargetMetadata(
  host: WorkbookKernelContext,
  input: WorkbookRangePlacementBundleInput,
  structuralEdit: StructuralEdit,
): WorkbookRangeFillMetadataPlan {
  const sourceSheetName = input.referenceOrigin.sheetName;
  const authoredSheetName = input.referenceOrigin.authoredSheetName
    ?? sourceSheetName;
  const sourceBounds = normalizeBounds(input.referenceOrigin.range);
  const rowOffset = input.targetStart.row - sourceBounds.topLeft.row;
  const colOffset = input.targetStart.col - sourceBounds.topLeft.col;
  const prepareFormula = (formula: string): string => translateFormulaReferences(
    rewriteFormulaReferencesForStructuralEdit(
      authoredSheetName === sourceSheetName
        ? formula
        : renameSheetRefsInFormula(
            formula,
            authoredSheetName,
            sourceSheetName,
            { locale: host.locale, decimalSeparator: host.decimalSeparator },
          ),
      structuralEdit,
      sourceSheetName,
      { locale: host.locale, decimalSeparator: host.decimalSeparator },
    ),
    rowOffset,
    colOffset,
  );
  const prepareDataValidation = (rule: DataValidationRule): DataValidationRule => {
    const condition = rewriteDataValidationConditionFormulas(
      rule.condition,
      prepareFormula,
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
    ).map((rule) => ({
      ...rule,
      condition: rewriteConditionalFormatConditionFormulas(
        rule.condition,
        prepareFormula,
      ),
    })),
    dataValidationRules: (cloneDataValidationRules(
      input.targetMetadataPlan.dataValidationRules,
    ) ?? []).map(prepareDataValidation),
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
  snapshot: Parameters<typeof cloneDocument>[0],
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
  host.invalidateDeletePlanningCaches();
  // Rebuild runtime-only plans against the restored document without
  // recalculating its snapshotted values. Recalculation would make volatile
  // formulas observably change during a rejected, unpublished command.
  host.rebuildFormulaPlan(host.state);
  host.pivotOrchestrator.restoreRuntimeSnapshot(pivotSnapshot);
  restorePublicationHosts(host, previous);
}

export const rangeMoveMethods = {
  deleteRangeCells(
    this: WorkbookKernelContext,
    input: WorkbookRangeDeleteCellsInput,
  ): WorkbookRangeDeleteCellsResult {
    const inputSnapshot = snapshotRangeDeleteInput(input);
    if ("ok" in inputSnapshot) return inputSnapshot;
    input = inputSnapshot;
    const invalidInput = getInvalidRangeDeleteInputError(this, input);
    if (invalidInput) return invalidInput;

    const structuralEdit = this.createCellShiftStructuralEdit(
      input.sheetId,
      input.range,
      "delete",
      input.shift,
    );
    const structuredReferencePlan = structuralEdit
      ? this.createProjectedStructuredReferenceMutationPlan(structuralEdit)
      : null;
    if (
      !structuralEdit
      || !structuredReferencePlan
      || !this.canApplyCellShiftStructuralEdit(structuralEdit, structuredReferencePlan)
    ) {
      return rangeDeleteError(
        "deleteShiftConflict",
        "The selected cells cannot be deleted without splitting a protected workbook owner.",
      );
    }

    // Planning owns the one immutable source snapshot used by both rollback
    // and every delete participant. Commit never re-projects live state.
    const snapshot = structuredReferencePlan.beforeDocument;
    const pivotSnapshot = this.pivotOrchestrator.createRuntimeSnapshot();
    const publication = beginDeferredPublication(this);
    try {
      if (!this.applyCellShiftStructuralEdit(
        structuralEdit,
        {
          refreshAutomaticPivotSources: false,
          structuredReferencePlan,
        },
      )) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return rangeDeleteError(
          "deleteShiftConflict",
          "The selected cells cannot be deleted without splitting a protected workbook owner.",
        );
      }
      const automaticPivotSourceIds = getAutomaticPivotSourceIds(this);
      const structuralPivotSourceIds = new Set(Object.keys(this.state.pivotSources));
      const semanticPivotSourceIds = new Set([
        ...automaticPivotSourceIds,
        ...structuralPivotSourceIds,
      ]);
      const pivotRuntimeSync = semanticPivotSourceIds.size > 0
        ? this.pivotOrchestrator.synchronizeRangeMoveSourceRuntime(
            semanticPivotSourceIds,
            structuralPivotSourceIds,
          )
        : { ok: true as const };
      if (!pivotRuntimeSync.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return rangeDeleteError(
          "deleteShiftConflict",
          "Deleting the selected cells requires an explicit Pivot refresh.",
        );
      }
    } catch {
      restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
      return rangeDeleteError(
        "deleteShiftConflict",
        "The selected cells could not be deleted atomically.",
      );
    }

    restorePublicationHosts(this, publication);
    try {
      this.persistState();
    } catch (cause) {
      restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
      throw cause;
    }
    this.notify();
    return { ok: true, changed: true };
  },

  placeRangeBundle(
    this: WorkbookKernelContext,
    input: WorkbookRangePlacementBundleInput,
  ): WorkbookRangePlacementBundleResult {
    const inputSnapshot = snapshotPlacementInput(input);
    if (!inputSnapshot.ok) return inputSnapshot.error;
    input = inputSnapshot.input;
    const invalidPlacementInput = getInvalidPlacementInputError(this, input);
    if (invalidPlacementInput) return invalidPlacementInput;
    const targetInput = getPlacementTargetBundleInput(input);
    const targetBounds = getTargetBounds(targetInput);
    let invalidTargetWrite: WorkbookRangeMoveBundleResult | null;
    try {
      invalidTargetWrite = getInvalidTargetWriteError(targetInput, targetBounds);
    } catch {
      return referenceMoveError(
        "invalidTargetWrite",
        "A range placement destination write contains unreadable nested data.",
      );
    }
    if (invalidTargetWrite) return invalidTargetWrite;
    let invalidTargetMetadata: WorkbookRangeMoveBundleResult | null;
    try {
      invalidTargetMetadata = getInvalidTargetMetadataError(targetInput, targetBounds);
    } catch {
      return referenceMoveError(
        "invalidTargetMetadata",
        "A range placement destination metadata plan contains unreadable nested data.",
      );
    }
    if (invalidTargetMetadata) return invalidTargetMetadata;

    const structuralEdit = this.createCellShiftStructuralEdit(
      input.targetSheetId,
      toRange(targetBounds),
      "insert",
      input.targetPlacement.shift,
    );
    if (!structuralEdit || !this.canApplyCellShiftStructuralEdit(structuralEdit)) {
      return referenceMoveError(
        "insertShiftConflict",
        "The target lane cannot be shifted without splitting a protected workbook structure.",
      );
    }

    let targetWrites: WorkbookRangeBundleDestinationWrite[];
    try {
      targetWrites = preparePlacementTargetWrites(this, input, structuralEdit);
    } catch {
      return referenceMoveError(
        "invalidTargetWrite",
        "A range placement destination transfer contains malformed nested data.",
      );
    }
    let targetMetadataPlan: WorkbookRangeFillMetadataPlan;
    try {
      targetMetadataPlan = preparePlacementTargetMetadata(this, input, structuralEdit);
    } catch {
      return referenceMoveError(
        "invalidTargetMetadata",
        "A range placement destination metadata plan contains malformed nested data.",
      );
    }

    const snapshot = cloneDocument(this.state);
    const pivotSnapshot = this.pivotOrchestrator.createRuntimeSnapshot();
    const publication = beginDeferredPublication(this);
    let committedResult: Extract<WorkbookFillResult, { ok: true }> | null = null;

    try {
      if (!this.applyCellShiftStructuralEdit(
        structuralEdit,
        { refreshAutomaticPivotSources: false },
      )) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return referenceMoveError(
          "insertShiftConflict",
          "The target lane cannot be shifted without splitting a protected workbook structure.",
        );
      }

      const targetMergeError = getTargetMergeError(this, targetInput, targetBounds);
      if (targetMergeError) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return targetMergeError;
      }
      const targetCoords = enumerateBounds(targetBounds);
      const targetPreflight = this.preflightRangeBundleClear(
        input.targetSheetId,
        targetCoords,
        targetMetadataPlan.borderPatches,
      );
      if (!targetPreflight.ok) {
        restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
        return targetPreflight;
      }

      const automaticPivotSourceIds = getAutomaticPivotSourceIds(this);
      const structuralPivotSourceIds = new Set(Object.keys(this.state.pivotSources));
      const semanticPivotSourceIds = new Set([
        ...automaticPivotSourceIds,
        ...structuralPivotSourceIds,
      ]);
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
            structuralPivotSourceIds,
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
            message: "The placement changes a Pivot source and requires an explicit refresh.",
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
      this.persistState();
    } catch (cause) {
      restoreRejectedMove(this, snapshot, pivotSnapshot, publication);
      throw cause;
    }
    this.notify();
    return committedResult?.warnings?.length
      ? { ok: true, changed: true, warnings: committedResult.warnings }
      : committedResult?.warning
        ? { ok: true, changed: true, warning: committedResult.warning }
        : { ok: true, changed: true };
  },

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
