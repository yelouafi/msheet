import {
  isCoordInBounds,
  isSingleCellBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import {
  colToLetter,
  coordToLabel,
  labelToCoord,
} from "@msheet/core/cell-address";
import { getSelectionBounds } from "@msheet/core/selection";
import type { CellCoord, SpreadsheetTable } from "@msheet/core/types";
import { getSpreadsheetTableVisibleBounds } from "@msheet/core/tables";
import {
  createPivotRangeSource,
  createPivotTableSource,
  DEFAULT_NEW_PIVOT_STYLE_OPTIONS,
  DEFAULT_PIVOT_GRAND_TOTAL_MODE,
  DEFAULT_PIVOT_REPORT_LAYOUT,
  DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
  PivotSourceResolutionError,
} from "@msheet/pivot";
import type {
  PivotDefinition,
} from "@msheet/core/pivot-definition";
import type {
  PivotSource,
  PivotSourceFieldKind,
  ResolvedPivotSource,
} from "@msheet/pivot";
import type {
  PivotTableResultState,
  SpreadsheetPivotTable,
} from "@msheet/workbook";
import {
  formatCellRange,
  parseCellRangeText,
} from "./conditional-format-ranges";

import type {
  PivotTableSessionContext,
  SpreadsheetCreatePivotTableResult,
  SpreadsheetPivotTableDestinationInput,
  SpreadsheetPivotTableDestinationSheetReadModel,
  SpreadsheetPivotTableExistingDestinationInput,
  SpreadsheetPivotTableInsertErrorCode,
  SpreadsheetPivotTableInsertReadModel,
  SpreadsheetPivotTableInitialFieldPlacement,
  SpreadsheetPivotTableRangeSourceInput,
} from "./pivot-table-session";

const FIRST_CELL: CellCoord = { row: 0, col: 0 };

export interface PivotFieldProfile {
  id: string;
  kind: PivotSourceFieldKind;
  name: string;
  isNumeric: boolean;
}

interface PreparedPivotSource {
  source: PivotSource;
  resolved: ResolvedPivotSource;
  label: string;
}

type PreparePivotSourceResult =
  | { ok: true; prepared: PreparedPivotSource }
  | { ok: false; code: SpreadsheetPivotTableInsertErrorCode };

export type ResolvedPivotTableDestination =
  | { kind: "newSheet" }
  | {
      kind: "existingSheet";
      sheetId: string;
      anchor: CellCoord;
    };

export function createPivotTableInsertReadModel(
  context: PivotTableSessionContext,
): SpreadsheetPivotTableInsertReadModel {
  const prepared = preparePivotSource(context);
  const destinationSheets = createPivotTableDestinationSheetReadModels(
    context.engine.getState(),
  );
  const destination: SpreadsheetPivotTableDestinationInput = {
    kind: "newSheet",
  };
  if (!prepared.ok) {
    return {
      canCreate: false,
      destination,
      destinationSheets,
      source: null,
      fields: [],
      errorCode: prepared.code,
    };
  }

  const profiles = createFieldProfiles(prepared.prepared.resolved);
  return {
    canCreate: true,
    destination,
    destinationSheets,
    source: {
      kind: prepared.prepared.source.kind,
      label: prepared.prepared.label,
    },
    fields: profiles.map((field) => ({
      ...field,
      defaultAreas: [],
    })),
  };
}

export function createPivotTableFromSelection(
  context: PivotTableSessionContext,
  destination: SpreadsheetPivotTableDestinationInput,
  initialFieldPlacement: SpreadsheetPivotTableInitialFieldPlacement = "empty",
): SpreadsheetCreatePivotTableResult {
  const prepared = preparePivotSource(context);
  if (!prepared.ok) return { ok: false, code: prepared.code };
  const resolvedDestination = resolvePivotTableDestination(
    destination,
    context.engine.getState(),
  );
  if (!resolvedDestination) return { ok: false, code: "invalidDestination" };

  const definition = createInitialDefinition(
    prepared.prepared.resolved,
    initialFieldPlacement,
  );
  const result = context.withDocumentHistoryResult(
    (): SpreadsheetCreatePivotTableResult => {
      const createdDestinationSheet = resolvedDestination.kind === "newSheet";
      const destinationSheetId = createdDestinationSheet
        ? context.engine.addSheet()
        : resolvedDestination.sheetId;
      const anchor = resolvedDestination.kind === "newSheet"
        ? FIRST_CELL
        : resolvedDestination.anchor;
      const source = context.engine.addPivotSource(
        prepared.prepared.source,
        prepared.prepared.resolved,
      );
      if (!source) {
        if (createdDestinationSheet) context.engine.removeSheet(destinationSheetId);
        return { ok: false, code: "creationFailed" };
      }

      const created = context.engine.createPivotTable({
        sourceId: source.id,
        sheetId: destinationSheetId,
        anchor,
        definition,
      });
      if (!created.ok) {
        context.engine.removePivotSource(source.id);
        if (createdDestinationSheet) context.engine.removeSheet(destinationSheetId);
        return {
          ok: false,
          code: "creationFailed",
          error: created.error,
        };
      }
      return { ok: true, pivotTable: created.pivotTable, source };
    },
    (created) => created.ok,
  );

  if (!result.ok) return result;
  context.setState({
    activeSheetId: result.pivotTable.sheetId,
    selection: context.buildSelectionState(
      result.pivotTable.anchor,
      result.pivotTable.anchor,
      result.pivotTable.sheetId,
    ),
    selectedSheetObjectId: null,
    ...context.resetEditingState(result.pivotTable.sheetId),
  });
  context.dismissClipboardOverlay();
  return result;
}

export function createFieldProfiles(
  resolved: Pick<ResolvedPivotSource, "fields">,
): PivotFieldProfile[] {
  return resolved.fields.map((field) => ({
    id: field.id,
    kind: field.kind,
    name: field.name,
    isNumeric: field.kind === "number",
  }));
}

export function createPivotTableDuplicateDestination(
  pivotTable: SpreadsheetPivotTable,
  resultState: PivotTableResultState | undefined,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): SpreadsheetPivotTableExistingDestinationInput {
  const range = resultState?.region?.range;
  if (!range) {
    return {
      kind: "existingSheet",
      sheetId: pivotTable.sheetId,
      anchor: coordToLabel(pivotTable.anchor),
    };
  }
  const height = range.end.row - range.start.row + 1;
  const width = range.end.col - range.start.col + 1;
  const candidates: CellCoord[] = [
    { row: range.end.row + 2, col: range.start.col },
    { row: range.start.row, col: range.end.col + 2 },
  ];
  const anchor = candidates.find((candidate) => (
    candidate.row >= 0
    && candidate.col >= 0
    && candidate.row + height <= document.config.rows
    && candidate.col + width <= document.config.cols
  )) ?? pivotTable.anchor;
  return {
    kind: "existingSheet",
    sheetId: pivotTable.sheetId,
    anchor: coordToLabel(anchor),
  };
}

export function createPivotTableDestinationSheetReadModels(
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): SpreadsheetPivotTableDestinationSheetReadModel[] {
  return document.sheetOrder.flatMap((sheetId) => {
    const sheet = document.sheets[sheetId];
    return sheet && sheet.visibility !== "hidden"
      ? [{ id: sheet.id, name: sheet.name }]
      : [];
  });
}

export function isPivotTableDestinationInput(
  value: unknown,
  allowNewSheet: boolean,
): value is SpreadsheetPivotTableDestinationInput {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  if (candidate.kind === "newSheet") return allowNewSheet;
  return candidate.kind === "existingSheet"
    && typeof candidate.sheetId === "string"
    && typeof candidate.anchor === "string";
}

export function isPivotTableRangeSourceInput(
  value: unknown,
): value is SpreadsheetPivotTableRangeSourceInput {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  return candidate.kind === "range"
    && typeof candidate.sheetId === "string"
    && typeof candidate.range === "string";
}

export function resolvePivotTableDestination(
  destination: SpreadsheetPivotTableDestinationInput,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): ResolvedPivotTableDestination | null {
  if (destination.kind === "newSheet") return destination;
  if (!document.sheets[destination.sheetId]) return null;
  const anchor = labelToCoord(destination.anchor.trim().replace(/\$/g, ""));
  if (
    !anchor
    || anchor.row < 0
    || anchor.col < 0
    || anchor.row >= document.config.rows
    || anchor.col >= document.config.cols
  ) {
    return null;
  }
  return {
    kind: "existingSheet",
    sheetId: destination.sheetId,
    anchor,
  };
}

type PrepareChangedPivotRangeSourceResult =
  | { ok: true; changed: false }
  | { ok: true; changed: true; source: PivotSource }
  | { ok: false };

export function prepareChangedPivotRangeSource(
  context: PivotTableSessionContext,
  currentSource: PivotSource,
  input: SpreadsheetPivotTableRangeSourceInput,
): PrepareChangedPivotRangeSourceResult {
  const document = context.engine.getState();
  if (!document.sheets[input.sheetId]) return { ok: false };
  const parsedRange = parseCellRangeText(input.range, document.config);
  if (!parsedRange) return { ok: false };

  const currentRangeInput = createPivotTableRangeSourceInput(
    currentSource,
    document,
  );
  if (!currentRangeInput) return { ok: false };
  if (
    currentRangeInput.sheetId === input.sheetId
    && areCellRangesEqual(
      parsedRange,
      parseCellRangeText(currentRangeInput.range, document.config)!,
    )
  ) {
    return { ok: true, changed: false };
  }

  try {
    const currentResolved = context.engine.resolvePivotSource(currentSource);
    const width = Math.abs(parsedRange.end.col - parsedRange.start.col) + 1;
    const candidateSource = createPivotRangeSource({
      id: currentSource.id,
      sheetId: input.sheetId,
      range: parsedRange,
      refreshPolicy: currentSource.refreshPolicy,
      fieldIds: Array.from(
        { length: width },
        (_, index) => `${currentSource.id}:candidate:${index + 1}`,
      ),
    });
    const candidateResolved = context.engine.resolvePivotSource(candidateSource);
    if (candidateResolved.records.length === 0) return { ok: false };

    const currentFieldIdByName = new Map(
      currentResolved.fields.map((field) => [field.name, field.id]),
    );
    const reservedFieldIds = new Set(
      currentResolved.fields.map((field) => field.id),
    );
    const assignedFieldIds = new Set<string>();
    let nextFieldIndex = 1;
    const nextFieldId = (): string => {
      while (
        reservedFieldIds.has(`${currentSource.id}:field:${nextFieldIndex}`)
        || assignedFieldIds.has(`${currentSource.id}:field:${nextFieldIndex}`)
      ) {
        nextFieldIndex += 1;
      }
      const fieldId = `${currentSource.id}:field:${nextFieldIndex}`;
      nextFieldIndex += 1;
      return fieldId;
    };
    const fieldIds = candidateResolved.fields.map((field) => {
      const retainedFieldId = currentFieldIdByName.get(field.name);
      const fieldId = retainedFieldId && !assignedFieldIds.has(retainedFieldId)
        ? retainedFieldId
        : nextFieldId();
      assignedFieldIds.add(fieldId);
      return fieldId;
    });
    return {
      ok: true,
      changed: true,
      source: createPivotRangeSource({
        id: currentSource.id,
        sheetId: input.sheetId,
        range: parsedRange,
        refreshPolicy: currentSource.refreshPolicy,
        fieldIds,
      }),
    };
  } catch (error) {
    if (error instanceof PivotSourceResolutionError) return { ok: false };
    throw error;
  }
}

export function createPivotTableRangeSourceInput(
  source: PivotSource,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): SpreadsheetPivotTableRangeSourceInput | null {
  if (source.kind === "range") {
    return {
      kind: "range",
      sheetId: source.sheetId,
      range: formatCellRange(source.range),
    };
  }
  const table = document.tables[source.tableId];
  if (!table) return null;
  return {
    kind: "range",
    sheetId: table.sheetId,
    range: formatCellRange(table.range),
  };
}

export function formatPivotSourceLabel(
  source: PivotSource,
  document: ReturnType<PivotTableSessionContext["engine"]["getState"]>,
): string {
  if (source.kind === "table") {
    return document.tables[source.tableId]?.name ?? source.tableId;
  }
  const sheetName = document.sheets[source.sheetId]?.name ?? source.sheetId;
  const serializedSheetName = /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheetName)
    ? sheetName
    : `'${sheetName.split("'").join("''")}'`;
  return `=${serializedSheetName}!${
    formatAbsoluteRangeLabel(normalizeBounds(source.range)).slice(1)
  }`;
}

function preparePivotSource(
  context: PivotTableSessionContext,
): PreparePivotSourceResult {
  const state = context.getState();
  if (state.editingCell) return { ok: false, code: "editing" };
  if (state.selection.ranges.length !== 1) {
    return { ok: false, code: "invalidSelection" };
  }

  const sourceId = nextPivotSourceId(context.engine.getPivotSources());
  const table = findCurrentStructuredReferenceTable(
    context.engine.getTables(),
    state.activeSheetId,
    state.selection.activeCell,
  );
  let source: PivotSource;
  let label: string;
  if (table) {
    source = createPivotTableSource({ id: sourceId, tableId: table.id });
    label = table.name;
  } else {
    const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
    const bounds = isSingleCellBounds(selectionBounds)
      ? context.engine.getCurrentRegion(
          state.activeSheetId,
          state.selection.activeCell,
        )
      : selectionBounds;
    if (!bounds) return { ok: false, code: "emptySource" };
    const hasHeaderValue = Array.from(
      { length: bounds.bottomRight.col - bounds.topLeft.col + 1 },
      (_, index) => bounds.topLeft.col + index,
    ).some((col) => {
      const cell = context.engine.getCellData(
        state.activeSheetId,
        bounds.topLeft.row,
        col,
      );
      return !!cell && (cell.input.trim() !== "" || cell.value !== null);
    });
    if (!hasHeaderValue) return { ok: false, code: "emptySource" };
    source = createPivotRangeSource({
      id: sourceId,
      sheetId: state.activeSheetId,
      range: toCellRange(bounds),
    });
    label = formatPivotSourceLabel(source, context.engine.getState());
  }

  try {
    const resolved = context.engine.resolvePivotSource(source);
    if (resolved.records.length === 0) {
      return { ok: false, code: "emptySource" };
    }
    return { ok: true, prepared: { source, resolved, label } };
  } catch (error) {
    if (error instanceof PivotSourceResolutionError) {
      return { ok: false, code: "invalidSource" };
    }
    throw error;
  }
}

function createInitialDefinition(
  resolved: ResolvedPivotSource,
  initialFieldPlacement: SpreadsheetPivotTableInitialFieldPlacement,
): PivotDefinition {
  const fields = createFieldProfiles(resolved);
  const automatic = initialFieldPlacement === "automatic";
  const numericFields = fields.filter((field) => field.isNumeric);
  const valueFields = automatic
    ? numericFields.length > 0 ? numericFields : fields.slice(0, 1)
    : [];
  return {
    rowFieldIds: automatic
      ? fields.filter((field) => !field.isNumeric).map((field) => field.id)
      : [],
    columnFieldIds: [],
    collapsedColumnMemberIds: [],
    collapsedRowMemberIds: [],
    dateGroupings: [],
    manualGroupings: [],
    numericGroupings: [],
    filters: [],
    grandTotalMode: DEFAULT_PIVOT_GRAND_TOTAL_MODE,
    reportLayout: DEFAULT_PIVOT_REPORT_LAYOUT,
    repeatItemLabels: DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
    showItemsWithNoDataFieldIds: [],
    sort: [],
    style: { ...DEFAULT_NEW_PIVOT_STYLE_OPTIONS },
    subtotals: [],
    measures: valueFields.map((field, index) => {
      const summarizeBy = field.isNumeric ? "sum" : "count";
      const prefix = field.isNumeric ? "Sum" : "Count";
      return {
        id: `${resolved.source.id}:measure:${index + 1}`,
        sourceFieldId: field.id,
        caption: `${prefix} of ${field.name}`,
        summarizeBy,
      };
    }),
  };
}

function areCellRangesEqual(
  left: { start: CellCoord; end: CellCoord },
  right: { start: CellCoord; end: CellCoord },
): boolean {
  const leftBounds = normalizeBounds(left);
  const rightBounds = normalizeBounds(right);
  return leftBounds.topLeft.row === rightBounds.topLeft.row
    && leftBounds.topLeft.col === rightBounds.topLeft.col
    && leftBounds.bottomRight.row === rightBounds.bottomRight.row
    && leftBounds.bottomRight.col === rightBounds.bottomRight.col;
}

function nextPivotSourceId(sources: Record<string, PivotSource>): string {
  let index = 1;
  while (sources[`pivot-source-${index}`]) index += 1;
  return `pivot-source-${index}`;
}

function toCellRange(bounds: RectBounds) {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function formatAbsoluteRangeLabel(bounds: RectBounds): string {
  const normalized = normalizeBounds(bounds);
  const start = formatAbsoluteCoordLabel(normalized.topLeft);
  const end = formatAbsoluteCoordLabel(normalized.bottomRight);
  return start === end ? `=${start}` : `=${start}:${end}`;
}

function formatAbsoluteCoordLabel(coord: CellCoord): string {
  return `$${colToLetter(coord.col)}$${coord.row + 1}`;
}

function findCurrentStructuredReferenceTable(
  tables: Record<string, SpreadsheetTable>,
  currentSheetId: string,
  currentCell: CellCoord | undefined,
): SpreadsheetTable | undefined {
  if (!currentCell) return undefined;

  return Object.values(tables).find((table) => {
    if (table.sheetId !== currentSheetId) return false;
    const visibleBounds = getSpreadsheetTableVisibleBounds(table);
    return !!visibleBounds && isCoordInBounds(visibleBounds, currentCell);
  });
}
