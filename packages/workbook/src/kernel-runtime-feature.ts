import { type CellCoord, type CellData, type CellRangeSnapshot, type CellValue, DEFAULT_COLS, DEFAULT_ROWS, DEFAULT_WORKSHEET_PRINT_SETTINGS, type DateOrderPreference, type DocumentMutationOptions, type DocumentSnapshot, ErrorType, type FormulaFunctionPack, FormulaFunctionRegistry, type FormulaLanguageSetting, type FormulaPivotDataRequest, type Listener, type NamedRange, type NumericBackend, type PersistedState, type PivotSourceDirtiness, type SelectionRange, type SpreadsheetDocumentState, SpreadsheetError, type SpreadsheetSettings, type WorkbookDocument, type Worksheet, boundsContainCoord, boundsToRegion, cellKey, cloneDocument, cloneDocumentCell, cloneFormulaRecalcPlan, clonePivotSources, cloneSheetObjects, cloneSpreadsheetTables, cloneWorksheetPrintSettings, createEmptyFormulaRecalcPlan, createFormulaFunctionRegistry, createPersistedSpreadsheetPivotTables, doBoundsIntersect, getNamedRangeStorageKey, hasWorksheetQualifierName, isFormulaInput, nextDefaultSheetName, normalizeBorderEdge, normalizeBounds, normalizeCurrencySetting, normalizeDataValidationRules, normalizeDocumentCustomColors, normalizeFunctionLanguageSetting, normalizeGridDimension, normalizeLocaleSetting, normalizeNamedRangeKey, normalizeSeparatorSetting, normalizeSheetCellFormats, normalizeSheetConditionalFormats, normalizeWorkbookSheetMetadata, normalizeWorksheetPrintSettings, normalizeWorksheetProtection, parseBorderEdgeKey, parseCellCoordKey, parseInput, rebuildFormulaRecalcPlan, recalculate, refreshCommittedCellInput, rememberDocumentCustomColor, renameNamedRangeQualifierRefsInFormula, resolveFormulaLocale, resolveMergeAnchor, restorePersistedSpreadsheetPivotTables, rewriteConditionalFormatConditionFormulas, rewriteFormulaOperand, syncFormulaRecalcPlanCell } from "./workbook-kernel-shared";
import {
  areFormulaFunctionPacksSemanticallyEqual,
  cloneOwnedFormulaFunctionPacks,
} from "./owned-formula-function-packs";
import {
  isWorkbookCellMaterialization,
  isWorkbookCellTransferPayload,
} from "./cell-transfer";
import type { WorkbookKernelContext } from "./workbook-kernel-context";
import type { WorkbookRuntimeIdentity } from "./workbook-kernel-shared";
import {
  createWorkbookHistoryCheckpoint,
  getWorkbookHistoryCheckpointPayload,
  type DocumentHistoryCheckpointPayload,
  type WorkbookHistoryCheckpoint,
} from "./history-checkpoint";
import {
  getGeneratedIdOrdinal,
  nextGeneratedIdOrdinal,
  planGeneratedIds,
  type GeneratedIdReservation,
} from "./generated-id";
import {
  validateNamedRangeStoreEntry,
  validateRawWorkbookDocumentIdentities,
  validateWorkbookDocumentInvariants,
} from "./workbook-document-validation";

function normalizeLegacyPerimeterBorderEdges(
  sheet: Worksheet,
  grid: { rows: number; cols: number },
): Worksheet["borderEdges"] {
  return Object.fromEntries(
    Object.entries(sheet.borderEdges ?? {}).map(([key, edge]) => {
      if (
        typeof edge !== "object"
        || edge === null
        || !("color" in edge)
      ) return [key, edge];
      const parsed = parseBorderEdgeKey(key);
      if (!parsed) return [key, edge];
      const normalized = normalizeBorderEdge(edge);
      if (parsed.axis === "horizontal" && parsed.line === 0) {
        return [key, { end: normalized.end }];
      }
      if (parsed.axis === "horizontal" && parsed.line === grid.rows) {
        return [key, { start: normalized.start }];
      }
      if (parsed.axis === "vertical" && parsed.line === 0) {
        return [key, { end: normalized.end }];
      }
      if (parsed.axis === "vertical" && parsed.line === grid.cols) {
        return [key, { start: normalized.start }];
      }
      return [key, edge];
    }),
  );
}

/** Detach every persistence-owned branch before normalization mutates it. */
function cloneLoadedWorkbookDocument(document: WorkbookDocument): WorkbookDocument {
  // Normalize explicitly supported legacy representations before strict
  // clone walkers project typed validation conditions and border owners.
  const defaultGrid = {
    rows: normalizeGridDimension(document.config?.rows, DEFAULT_ROWS),
    cols: normalizeGridDimension(document.config?.cols, DEFAULT_COLS),
  };
  const sheets = Object.fromEntries(
    Object.entries(document.sheets).map(([sheetId, sheet]) => [
      sheetId,
      {
        ...sheet,
        borderEdges: normalizeLegacyPerimeterBorderEdges(sheet, {
          rows: normalizeGridDimension(sheet.gridRows, defaultGrid.rows),
          cols: normalizeGridDimension(sheet.gridCols, defaultGrid.cols),
        }),
        dataValidationRules: normalizeDataValidationRules(
          sheet.dataValidationRules,
        ),
      },
    ]),
  );
  const runtimeSnapshot = cloneDocument({
    sheets,
    sheetOrder: document.sheetOrder,
    namedRanges: document.namedRanges ?? {},
    tables: document.tables ?? {},
    pivotSources: document.pivotSources ?? {},
    pivotTables: restorePersistedSpreadsheetPivotTables(document.pivotTables),
    sheetObjects: document.sheetObjects ?? {},
    config: defaultGrid,
  });

  return {
    sheets: runtimeSnapshot.sheets,
    sheetOrder: runtimeSnapshot.sheetOrder,
    ...(document.config ? { config: { ...document.config } } : {}),
    namedRanges: runtimeSnapshot.namedRanges,
    tables: runtimeSnapshot.tables,
    pivotSources: runtimeSnapshot.pivotSources ?? {},
    pivotTables: createPersistedSpreadsheetPivotTables(runtimeSnapshot.pivotTables),
    sheetObjects: runtimeSnapshot.sheetObjects ?? {},
    ...(document.locale !== undefined ? { locale: document.locale } : {}),
    ...(document.functionLanguage !== undefined
      ? { functionLanguage: document.functionLanguage }
      : {}),
    ...(document.dateOrderPreference !== undefined
      ? { dateOrderPreference: document.dateOrderPreference }
      : {}),
    ...(document.decimalSeparator !== undefined
      ? { decimalSeparator: document.decimalSeparator }
      : {}),
    ...(document.thousandsSeparator !== undefined
      ? { thousandsSeparator: document.thousandsSeparator }
      : {}),
    ...(document.currencySymbol !== undefined
      ? { currencySymbol: document.currencySymbol }
      : {}),
    ...(document.customColors
      ? { customColors: [...document.customColors] }
      : {}),
  };
}

const RESTORABLE_CELL_FIELDS = new Set([
  "input",
  "value",
  "source",
  "format",
  "spill",
  "hyperlink",
  "note",
  "commentThread",
]);

function cloneRestorableCell(candidate: unknown): CellData {
  if (typeof candidate !== "object" || candidate === null || Array.isArray(candidate)) {
    throw new TypeError("Cell snapshot must be an object.");
  }
  const record = candidate as Record<string, unknown>;
  if (Object.keys(record).some((field) => !RESTORABLE_CELL_FIELDS.has(field))) {
    throw new TypeError("Cell snapshot contains an unsupported field.");
  }
  const transferPayload = {
    input: record.input,
    ...(record.format !== undefined ? { format: record.format } : {}),
    ...(record.hyperlink !== undefined ? { hyperlink: record.hyperlink } : {}),
    ...(record.note !== undefined ? { note: record.note } : {}),
    ...(record.commentThread !== undefined
      ? { commentThread: record.commentThread }
      : {}),
  };
  const formulaSource = (
    typeof record.source === "object"
    && record.source !== null
    && !Array.isArray(record.source)
    && (record.source as { kind?: unknown }).kind === "formula"
    && Object.keys(record.source).length === 1
  );
  if (
    !isWorkbookCellTransferPayload(transferPayload)
    || !Object.prototype.hasOwnProperty.call(record, "value")
    || !isWorkbookCellMaterialization({
      value: record.value,
      ...(record.source !== undefined && !formulaSource
        ? { source: record.source }
        : {}),
    })
  ) {
    throw new TypeError("Cell snapshot is malformed.");
  }
  if (record.spill !== undefined) {
    const spill = record.spill as Record<string, unknown>;
    const validAnchor = (
      typeof spill === "object"
      && spill !== null
      && !Array.isArray(spill)
      && spill.kind === "anchor"
      && Object.keys(spill).every((key) => key === "kind" || key === "width" || key === "height")
      && Number.isSafeInteger(spill.width)
      && (spill.width as number) > 0
      && Number.isSafeInteger(spill.height)
      && (spill.height as number) > 0
    );
    const anchor = spill?.anchor as Record<string, unknown> | undefined;
    const validChild = (
      typeof spill === "object"
      && spill !== null
      && !Array.isArray(spill)
      && spill.kind === "child"
      && Object.keys(spill).every((key) => key === "kind" || key === "anchor")
      && typeof anchor === "object"
      && anchor !== null
      && !Array.isArray(anchor)
      && Object.keys(anchor).every((key) => key === "row" || key === "col")
      && Number.isSafeInteger(anchor.row)
      && (anchor.row as number) >= 0
      && Number.isSafeInteger(anchor.col)
      && (anchor.col as number) >= 0
    );
    if (!validAnchor && !validChild) {
      throw new TypeError("Cell snapshot spill state is malformed.");
    }
  }
  return cloneDocumentCell(candidate as CellData);
}

function cloneCellRangeSnapshotForRestore(
  snapshot: CellRangeSnapshot,
): CellRangeSnapshot {
  if (typeof snapshot !== "object" || snapshot === null || Array.isArray(snapshot)) {
    throw new TypeError("Cell range snapshot must be an object.");
  }
  if (typeof snapshot.sheetId !== "string") {
    throw new TypeError("Cell range snapshot sheetId must be a string.");
  }
  const range = snapshot.range;
  if (
    typeof range !== "object"
    || range === null
    || typeof range.start !== "object"
    || range.start === null
    || typeof range.end !== "object"
    || range.end === null
    || !Number.isSafeInteger(range.start.row)
    || range.start.row < 0
    || !Number.isSafeInteger(range.start.col)
    || range.start.col < 0
    || !Number.isSafeInteger(range.end.row)
    || range.end.row < 0
    || !Number.isSafeInteger(range.end.col)
    || range.end.col < 0
  ) {
    throw new TypeError("Cell range snapshot range must contain non-negative integer coordinates.");
  }
  const bounds = normalizeBounds(range);

  if (
    typeof snapshot.cells !== "object"
    || snapshot.cells === null
    || Array.isArray(snapshot.cells)
  ) {
    throw new TypeError("Cell range snapshot cells must be an object.");
  }
  const cells: Record<string, CellData> = {};
  for (const [key, cell] of Object.entries(snapshot.cells)) {
    const coord = parseCellCoordKey(key);
    if (!coord || !boundsContainCoord(bounds, coord)) {
      throw new TypeError(`Cell range snapshot coordinate "${key}" is outside its range.`);
    }
    cells[key] = cloneRestorableCell(cell);
  }

  if (
    typeof snapshot.config !== "object"
    || snapshot.config === null
    || !Number.isSafeInteger(snapshot.config.rows)
    || snapshot.config.rows < 1
    || !Number.isSafeInteger(snapshot.config.cols)
    || snapshot.config.cols < 1
  ) {
    throw new TypeError("Cell range snapshot config must contain positive integer dimensions.");
  }
  if (
    typeof snapshot.sheetGridSizes !== "object"
    || snapshot.sheetGridSizes === null
    || Array.isArray(snapshot.sheetGridSizes)
  ) {
    throw new TypeError("Cell range snapshot sheetGridSizes must be an object.");
  }
  const sheetGridSizes: CellRangeSnapshot["sheetGridSizes"] = {};
  for (const [sheetId, gridSize] of Object.entries(snapshot.sheetGridSizes)) {
    if (
      typeof gridSize !== "object"
      || gridSize === null
      || (gridSize.gridRows !== undefined
        && (!Number.isSafeInteger(gridSize.gridRows) || gridSize.gridRows < 1))
      || (gridSize.gridCols !== undefined
        && (!Number.isSafeInteger(gridSize.gridCols) || gridSize.gridCols < 1))
    ) {
      throw new TypeError(`Cell range snapshot grid size for "${sheetId}" is invalid.`);
    }
    sheetGridSizes[sheetId] = {
      ...(gridSize.gridRows !== undefined ? { gridRows: gridSize.gridRows } : {}),
      ...(gridSize.gridCols !== undefined ? { gridCols: gridSize.gridCols } : {}),
    };
  }

  return {
    cells,
    config: { rows: snapshot.config.rows, cols: snapshot.config.cols },
    range: boundsToRegion(bounds),
    sheetGridSizes,
    sheetId: snapshot.sheetId,
  };
}

function cloneCellCoordForRestore(row: number, col: number): CellCoord {
  if (
    !Number.isSafeInteger(row)
    || row < 0
    || !Number.isSafeInteger(col)
    || col < 0
  ) {
    throw new TypeError("Cell snapshot coordinate must contain non-negative integers.");
  }
  return { row, col };
}

function requireRecord(
  value: unknown,
  label: string,
): asserts value is Record<string, unknown> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    throw new TypeError(`${label} must be an object.`);
  }
}

function requirePositiveGridDimension(value: unknown, label: string): number {
  if (!Number.isSafeInteger(value) || (value as number) < 1) {
    throw new TypeError(`${label} must be a positive safe integer.`);
  }
  return value as number;
}

function requireRangeWithinGrid(
  value: unknown,
  label: string,
  rows: number,
  cols: number,
): SelectionRange {
  requireRecord(value, label);
  requireRecord(value.start, `${label} start`);
  requireRecord(value.end, `${label} end`);
  const start = cloneCellCoordForRestore(
    value.start.row as number,
    value.start.col as number,
  );
  const end = cloneCellCoordForRestore(
    value.end.row as number,
    value.end.col as number,
  );
  if (
    start.row > end.row
    || start.col > end.col
    || end.row >= rows
    || end.col >= cols
  ) {
    throw new TypeError(`${label} must be ordered and contained by its worksheet grid.`);
  }
  return { start, end };
}

function requireIndexedMap(
  value: unknown,
  label: string,
  limit: number,
  validateValue: (entry: unknown, entryLabel: string) => void,
): void {
  requireRecord(value, label);
  for (const [key, entry] of Object.entries(value)) {
    const index = Number(key);
    if (
      !/^(0|[1-9]\d*)$/.test(key)
      || !Number.isSafeInteger(index)
      || index >= limit
    ) {
      throw new TypeError(`${label} contains invalid index "${key}".`);
    }
    validateValue(entry, `${label} index ${key}`);
  }
}

function validateDocumentSnapshotEnvelope(snapshot: unknown): asserts snapshot is DocumentSnapshot {
  requireRecord(snapshot, "Document snapshot");
  requireRecord(snapshot.config, "Document snapshot config");
  const rows = requirePositiveGridDimension(snapshot.config.rows, "Document snapshot rows");
  const cols = requirePositiveGridDimension(snapshot.config.cols, "Document snapshot cols");
  requireRecord(snapshot.sheets, "Document snapshot sheets");
  if (!Array.isArray(snapshot.sheetOrder) || snapshot.sheetOrder.length === 0) {
    throw new TypeError("Document snapshot sheetOrder must contain at least one sheet id.");
  }
  const sheetOrder = snapshot.sheetOrder;
  const sheetIds = new Set<string>();
  for (const sheetId of sheetOrder) {
    if (typeof sheetId !== "string" || sheetId.length === 0 || sheetIds.has(sheetId)) {
      throw new TypeError("Document snapshot sheetOrder contains an invalid or duplicate id.");
    }
    sheetIds.add(sheetId);
  }
  const storedSheetIds = Object.keys(snapshot.sheets);
  if (
    storedSheetIds.length !== sheetIds.size
    || storedSheetIds.some((sheetId) => !sheetIds.has(sheetId))
  ) {
    throw new TypeError("Document snapshot sheets and sheetOrder must contain the same ids.");
  }

  const gridBySheetId = new Map<string, { rows: number; cols: number }>();
  const sheetNames = new Set<string>();
  for (const [sheetId, value] of Object.entries(snapshot.sheets)) {
    requireRecord(value, `Worksheet "${sheetId}"`);
    if (value.id !== sheetId || typeof value.name !== "string" || value.name.length === 0) {
      throw new TypeError(`Worksheet "${sheetId}" has invalid identity metadata.`);
    }
    const normalizedName = value.name.toLocaleUpperCase();
    if (sheetNames.has(normalizedName)) {
      throw new TypeError(`Worksheet name "${value.name}" is duplicated.`);
    }
    sheetNames.add(normalizedName);
    const sheetRows = value.gridRows === undefined
      ? rows
      : requirePositiveGridDimension(value.gridRows, `Worksheet "${sheetId}" rows`);
    const sheetCols = value.gridCols === undefined
      ? cols
      : requirePositiveGridDimension(value.gridCols, `Worksheet "${sheetId}" cols`);
    gridBySheetId.set(sheetId, { rows: sheetRows, cols: sheetCols });

    requireRecord(value.cells, `Worksheet "${sheetId}" cells`);
    for (const [key, cell] of Object.entries(value.cells)) {
      const coord = parseCellCoordKey(key);
      if (!coord || coord.row >= sheetRows || coord.col >= sheetCols) {
        throw new TypeError(`Worksheet "${sheetId}" contains invalid cell key "${key}".`);
      }
      cloneRestorableCell(cell);
    }
    requireRecord(value.merges, `Worksheet "${sheetId}" merges`);
    for (const [key, merge] of Object.entries(value.merges)) {
      const range = requireRangeWithinGrid(
        merge,
        `Worksheet "${sheetId}" merge "${key}"`,
        sheetRows,
        sheetCols,
      );
      if (key !== cellKey(range.start.row, range.start.col)) {
        throw new TypeError(`Worksheet "${sheetId}" merge key "${key}" is not canonical.`);
      }
    }
    requireRecord(value.borderEdges, `Worksheet "${sheetId}" border edges`);
    requireIndexedMap(
      value.columnWidths,
      `Worksheet "${sheetId}" column widths`,
      sheetCols,
      (entry, label) => {
        if (typeof entry !== "number" || !Number.isFinite(entry) || entry < 0) {
          throw new TypeError(`${label} must be a non-negative finite number.`);
        }
      },
    );
    requireIndexedMap(
      value.rowHeights,
      `Worksheet "${sheetId}" row heights`,
      sheetRows,
      (entry, label) => {
        if (typeof entry !== "number" || !Number.isFinite(entry) || entry < 0) {
          throw new TypeError(`${label} must be a non-negative finite number.`);
        }
      },
    );
    for (const [field, limit] of [
      ["hiddenColumns", sheetCols],
      ["hiddenRows", sheetRows],
      ["filteredRows", sheetRows],
    ] as const) {
      if (value[field] === undefined) continue;
      requireIndexedMap(
        value[field],
        `Worksheet "${sheetId}" ${field}`,
        limit,
        (entry, label) => {
          if (typeof entry !== "boolean") throw new TypeError(`${label} must be boolean.`);
        },
      );
    }
    for (const [field, limit] of [
      ["frozenRows", sheetRows],
      ["frozenColumns", sheetCols],
    ] as const) {
      if (
        value[field] !== undefined
        && (
          !Number.isSafeInteger(value[field])
          || (value[field] as number) < 0
          || (value[field] as number) > limit
        )
      ) {
        throw new TypeError(`Worksheet "${sheetId}" ${field} is invalid.`);
      }
    }
    for (const field of ["rowGroups", "columnGroups", "conditionalFormats", "dataValidationRules"] as const) {
      if (value[field] !== undefined && !Array.isArray(value[field])) {
        throw new TypeError(`Worksheet "${sheetId}" ${field} must be an array.`);
      }
    }
    for (const field of ["filters", "printSettings", "protection"] as const) {
      if (value[field] !== undefined) requireRecord(value[field], `Worksheet "${sheetId}" ${field}`);
    }
  }

  for (const field of ["namedRanges", "tables", "pivotSources", "pivotTables", "sheetObjects"] as const) {
    const value = snapshot[field];
    if (value === undefined && (field === "pivotSources" || field === "pivotTables" || field === "sheetObjects")) continue;
    requireRecord(value, `Document snapshot ${field}`);
  }

  for (const namedRange of Object.values(snapshot.namedRanges as Record<string, unknown>)) {
    requireRecord(namedRange, "Document snapshot named range");
    if (typeof namedRange.name !== "string" || namedRange.name.length === 0) {
      throw new TypeError("Document snapshot named range has invalid identity metadata.");
    }
    if (namedRange.referenceError === undefined && !sheetIds.has(namedRange.sheetId as string)) {
      throw new TypeError(`Named range "${namedRange.name}" targets a missing worksheet.`);
    }
    if (namedRange.referenceError === undefined && namedRange.refersTo === undefined) {
      const grid = gridBySheetId.get(namedRange.sheetId as string)!;
      requireRangeWithinGrid(namedRange, `Named range "${namedRange.name}"`, grid.rows, grid.cols);
    }
    if (isObjectWithKind(namedRange.scope, "worksheet") && !sheetIds.has(namedRange.scope.sheetId as string)) {
      throw new TypeError(`Named range "${namedRange.name}" has a missing worksheet scope.`);
    }
  }

  const tableIds = new Set<string>();
  for (const [tableId, table] of Object.entries(snapshot.tables as Record<string, unknown>)) {
    requireRecord(table, `Table "${tableId}"`);
    if (table.id !== tableId || typeof table.name !== "string" || !sheetIds.has(table.sheetId as string)) {
      throw new TypeError(`Table "${tableId}" has invalid identity or worksheet metadata.`);
    }
    const grid = gridBySheetId.get(table.sheetId as string)!;
    requireRangeWithinGrid(table.range, `Table "${tableId}" range`, grid.rows, grid.cols);
    if (!Array.isArray(table.columns)) throw new TypeError(`Table "${tableId}" columns must be an array.`);
    tableIds.add(tableId);
  }

  const pivotSourceIds = new Set<string>();
  for (const [sourceId, source] of Object.entries((snapshot.pivotSources ?? {}) as Record<string, unknown>)) {
    requireRecord(source, `Pivot source "${sourceId}"`);
    if (source.id !== sourceId || !Number.isSafeInteger(source.revision) || (source.revision as number) < 1) {
      throw new TypeError(`Pivot source "${sourceId}" has invalid identity metadata.`);
    }
    if (source.kind === "range") {
      if (!sheetIds.has(source.sheetId as string) || !Array.isArray(source.fieldIds)) {
        throw new TypeError(`Pivot source "${sourceId}" has invalid range metadata.`);
      }
      const grid = gridBySheetId.get(source.sheetId as string)!;
      requireRangeWithinGrid(source.range, `Pivot source "${sourceId}" range`, grid.rows, grid.cols);
    } else if (source.kind === "table") {
      if (!tableIds.has(source.tableId as string)) {
        throw new TypeError(`Pivot source "${sourceId}" targets a missing table.`);
      }
    } else {
      throw new TypeError(`Pivot source "${sourceId}" has an unsupported kind.`);
    }
    pivotSourceIds.add(sourceId);
  }

  for (const [pivotTableId, pivotTable] of Object.entries((snapshot.pivotTables ?? {}) as Record<string, unknown>)) {
    requireRecord(pivotTable, `PivotTable "${pivotTableId}"`);
    if (
      pivotTable.id !== pivotTableId
      || !pivotSourceIds.has(pivotTable.sourceId as string)
      || !sheetIds.has(pivotTable.sheetId as string)
    ) {
      throw new TypeError(`PivotTable "${pivotTableId}" has invalid graph metadata.`);
    }
    const grid = gridBySheetId.get(pivotTable.sheetId as string)!;
    requireRecord(pivotTable.anchor, `PivotTable "${pivotTableId}" anchor`);
    const anchor = cloneCellCoordForRestore(
      pivotTable.anchor.row as number,
      pivotTable.anchor.col as number,
    );
    if (anchor.row >= grid.rows || anchor.col >= grid.cols) {
      throw new TypeError(`PivotTable "${pivotTableId}" anchor is outside its worksheet.`);
    }
    requireRecord(pivotTable.definition, `PivotTable "${pivotTableId}" definition`);
  }

  for (const [objectId, sheetObject] of Object.entries((snapshot.sheetObjects ?? {}) as Record<string, unknown>)) {
    requireRecord(sheetObject, `Sheet object "${objectId}"`);
    if (sheetObject.id !== objectId || !sheetIds.has(sheetObject.sheetId as string)) {
      throw new TypeError(`Sheet object "${objectId}" has invalid graph metadata.`);
    }
    requireRecord(sheetObject.anchor, `Sheet object "${objectId}" anchor`);
    requireRecord(sheetObject.anchor.cell, `Sheet object "${objectId}" anchor cell`);
    const grid = gridBySheetId.get(sheetObject.sheetId as string)!;
    const anchor = cloneCellCoordForRestore(
      sheetObject.anchor.cell.row as number,
      sheetObject.anchor.cell.col as number,
    );
    if (anchor.row >= grid.rows || anchor.col >= grid.cols) {
      throw new TypeError(`Sheet object "${objectId}" anchor is outside its worksheet.`);
    }
    if (sheetObject.kind === "slicer") {
      requireRecord(sheetObject.slicer, `Sheet object "${objectId}" slicer`);
    } else if (sheetObject.kind !== "chart" && sheetObject.kind !== "image") {
      throw new TypeError(`Sheet object "${objectId}" has an unsupported kind.`);
    }
  }

  for (const [sheetId, sheet] of Object.entries(snapshot.sheets as Record<string, Record<string, unknown>>)) {
    for (const [key, cell] of Object.entries(sheet.cells as Record<string, CellData>)) {
      if (cell.hyperlink?.kind !== "range") continue;
      const grid = gridBySheetId.get(cell.hyperlink.sheetId);
      if (!grid) throw new TypeError(`Worksheet "${sheetId}" cell "${key}" hyperlink targets a missing worksheet.`);
      requireRangeWithinGrid(cell.hyperlink.range, `Worksheet "${sheetId}" cell "${key}" hyperlink`, grid.rows, grid.cols);
    }
  }
}

function isObjectWithKind(
  value: unknown,
  kind: string,
): value is Record<string, unknown> & { kind: string } {
  return typeof value === "object" && value !== null && !Array.isArray(value)
    && (value as { kind?: unknown }).kind === kind;
}

function captureDocumentHistoryPayload(
  host: WorkbookKernelContext,
): DocumentHistoryCheckpointPayload {
  return {
    kind: "document",
    document: cloneDocument(host.state),
    formulaRecalcPlan: cloneFormulaRecalcPlan(host.formulaRecalcPlan),
    pivotRuntime: host.pivotOrchestrator.createRuntimeSnapshot(),
    counters: {
      sheet: host.sheetCounter,
      table: host.tableCounter,
      nextBorderWriteOrder: host.nextBorderWriteOrder,
      conditionalFormat: host.conditionalFormatCounter,
      dataValidation: host.dataValidationCounter,
      sheetObject: host.sheetObjectCounter,
    },
  };
}

function restoreDocumentHistoryPayload(
  host: WorkbookKernelContext,
  payload: DocumentHistoryCheckpointPayload,
): void {
  const document = cloneDocument(payload.document);
  const formulaRecalcPlan = cloneFormulaRecalcPlan(payload.formulaRecalcPlan);
  host.state = {
    ...document,
    pivotSources: document.pivotSources ?? {},
    pivotTables: document.pivotTables ?? {},
    sheetObjects: document.sheetObjects ?? {},
  };
  host.formulaRecalcPlan = formulaRecalcPlan;
  host.sheetCounter = payload.counters.sheet;
  host.tableCounter = payload.counters.table;
  host.nextBorderWriteOrder = payload.counters.nextBorderWriteOrder;
  host.conditionalFormatCounter = payload.counters.conditionalFormat;
  host.dataValidationCounter = payload.counters.dataValidation;
  host.sheetObjectCounter = payload.counters.sheetObject;
  host.pivotOrchestrator.restoreRuntimeSnapshot(payload.pivotRuntime);
  host.invalidateDeletePlanningCaches();
}

export const runtimeMethods = {
  subscribe(this: WorkbookKernelContext, listener: Listener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  },

  getState(this: WorkbookKernelContext): SpreadsheetDocumentState {
    return this.state;
  },

  getRuntimeRevision(this: WorkbookKernelContext): number {
    return this.runtimeRevision;
  },

  getRuntimeIdentity(this: WorkbookKernelContext): WorkbookRuntimeIdentity {
    return this.runtimeIdentity;
  },

  createDocumentSnapshot(this: WorkbookKernelContext): DocumentSnapshot {
    return cloneDocument(this.state);
  },

  createCellSnapshot(this: WorkbookKernelContext, sheetId: string, row: number, col: number): CellData | undefined {
    const cell = this.state.sheets[sheetId]?.cells[cellKey(row, col)];
    return cell ? cloneDocumentCell(cell) : undefined;
  },

  createCellRangeSnapshot(this: WorkbookKernelContext, sheetId: string, range: SelectionRange): CellRangeSnapshot {
    const sheet = this.state.sheets[sheetId];
    const requestedBounds = normalizeBounds(range);
    let bounds = requestedBounds;
    for (const merge of Object.values(sheet?.merges ?? {})) {
      const mergeBounds = normalizeBounds(merge);
      if (!doBoundsIntersect(requestedBounds, mergeBounds)) continue;
      bounds = {
        topLeft: {
          row: Math.min(bounds.topLeft.row, mergeBounds.topLeft.row),
          col: Math.min(bounds.topLeft.col, mergeBounds.topLeft.col),
        },
        bottomRight: {
          row: Math.max(bounds.bottomRight.row, mergeBounds.bottomRight.row),
          col: Math.max(bounds.bottomRight.col, mergeBounds.bottomRight.col),
        },
      };
    }
    const cells: Record<string, CellData> = {};
    for (const [key, cell] of Object.entries(sheet?.cells ?? {})) {
      const coord = parseCellCoordKey(key);
      if (!coord || !boundsContainCoord(bounds, coord)) continue;
      cells[key] = cloneDocumentCell(cell);
    }
    return {
      cells,
      config: { ...this.state.config },
      range: boundsToRegion(bounds),
      sheetGridSizes: Object.fromEntries(
        Object.entries(this.state.sheets).map(([id, sheet]) => [
          id,
          {
            ...(sheet.gridCols !== undefined ? { gridCols: sheet.gridCols } : {}),
            ...(sheet.gridRows !== undefined ? { gridRows: sheet.gridRows } : {}),
          },
        ]),
      ),
      sheetId,
    };
  },

  captureDocumentHistoryCheckpoint(this: WorkbookKernelContext): WorkbookHistoryCheckpoint {
    return createWorkbookHistoryCheckpoint(
      this.runtimeIdentity,
      captureDocumentHistoryPayload(this),
    );
  },

  captureCellHistoryCheckpoint(this: WorkbookKernelContext, sheetId: string, row: number, col: number): WorkbookHistoryCheckpoint {
    const coord = cloneCellCoordForRestore(row, col);
    const sheet = this.state.sheets[sheetId];
    if (!sheet) throw new TypeError(`Worksheet "${sheetId}" does not exist.`);
    const rows = normalizeGridDimension(sheet.gridRows, this.state.config.rows);
    const cols = normalizeGridDimension(sheet.gridCols, this.state.config.cols);
    if (coord.row >= rows || coord.col >= cols) {
      throw new TypeError("Cell history checkpoint coordinate is outside its worksheet grid.");
    }
    return createWorkbookHistoryCheckpoint(this.runtimeIdentity, {
      kind: "cell",
      sheetId,
      row: coord.row,
      col: coord.col,
      cell: this.createCellSnapshot(sheetId, coord.row, coord.col),
    });
  },

  captureCellRangeHistoryCheckpoint(this: WorkbookKernelContext, sheetId: string, range: SelectionRange): WorkbookHistoryCheckpoint {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) throw new TypeError(`Worksheet "${sheetId}" does not exist.`);
    const bounds = normalizeBounds({
      start: cloneCellCoordForRestore(range.start.row, range.start.col),
      end: cloneCellCoordForRestore(range.end.row, range.end.col),
    });
    return createWorkbookHistoryCheckpoint(this.runtimeIdentity, {
      kind: "cellRange",
      snapshot: this.createCellRangeSnapshot(sheetId, boundsToRegion(bounds)),
    });
  },

  restoreHistoryCheckpoint(this: WorkbookKernelContext, checkpoint: WorkbookHistoryCheckpoint): boolean {
    const payload = getWorkbookHistoryCheckpointPayload(
      this.runtimeIdentity,
      checkpoint,
    );
    if (!payload) return false;

    const fallback = captureDocumentHistoryPayload(this);
    const listeners = this.listeners;
    const persistence = this.persistence;
    const runtimeRevision = this.runtimeRevision;
    this.listeners = new Set();
    this.persistence = null;

    let restored = true;
    try {
      if (payload.kind === "document") {
        restoreDocumentHistoryPayload(this, payload);
        this.reapplyFiltersForDocument(this.state);
        this.pivotOrchestrator.rebuildResultStates();
        this.doRecalc();
      } else if (payload.kind === "cellRange") {
        restored = this.restoreCellRangeSnapshot(payload.snapshot);
      } else {
        restored = this.restoreCellSnapshot(
          payload.sheetId,
          payload.row,
          payload.col,
          payload.cell,
        );
      }
    } catch (error) {
      restoreDocumentHistoryPayload(this, fallback);
      this.listeners = listeners;
      this.persistence = persistence;
      this.runtimeRevision = runtimeRevision;
      throw error;
    }

    this.listeners = listeners;
    this.persistence = persistence;
    this.runtimeRevision = runtimeRevision;
    if (!restored) {
      restoreDocumentHistoryPayload(this, fallback);
      return false;
    }

    try {
      this.persistState();
    } catch (error) {
      restoreDocumentHistoryPayload(this, fallback);
      this.runtimeRevision = runtimeRevision;
      throw error;
    }
    this.notify();
    return true;
  },

  canUseCellSnapshotHistory(this: WorkbookKernelContext, sheetId: string): boolean {
    return Boolean(this.state.sheets[sheetId])
      && !Object.values(this.state.tables).some((table) => table.sheetId === sheetId);
  },

  canUseCellRangeSnapshotHistory(this: WorkbookKernelContext, sheetId: string): boolean {
    return this.canUseCellSnapshotHistory(sheetId);
  },

  restoreCellSnapshot(this: WorkbookKernelContext, sheetId: string, row: number, col: number, snapshot: CellData | undefined): boolean {
    const coord = cloneCellCoordForRestore(row, col);
    const restoredCell = snapshot === undefined
      ? undefined
      : cloneRestorableCell(snapshot);
    if (!this.state.sheets[sheetId]) return false;
    const key = cellKey(coord.row, coord.col);
    const qualifiedKey = `${sheetId}!${key}`;
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      if (restoredCell) {
        sheet.cells[key] = restoredCell;
      } else {
        delete sheet.cells[key];
      }
      this.syncFormulaPlanCell(document, sheetId, key);
    }, {
      dirtyFormulaRoots: [qualifiedKey],
      dirtyPivotSourceCells: [qualifiedKey],
    });
    return true;
  },

  restoreCellRangeSnapshot(this: WorkbookKernelContext, snapshot: CellRangeSnapshot): boolean {
    const restoredSnapshot = cloneCellRangeSnapshotForRestore(snapshot);
    if (!this.state.sheets[restoredSnapshot.sheetId]) return false;
    const bounds = normalizeBounds(restoredSnapshot.range);
    this.updateDocument((document) => {
      const sheet = document.sheets[restoredSnapshot.sheetId];
      if (!sheet) return;
      for (const key of Object.keys(sheet.cells)) {
        const coord = parseCellCoordKey(key);
        if (coord && boundsContainCoord(bounds, coord)) {
          delete sheet.cells[key];
        }
      }
      for (const [key, cell] of Object.entries(restoredSnapshot.cells)) {
        sheet.cells[key] = cell;
      }
      document.config = { ...restoredSnapshot.config };
      for (const [id, gridSize] of Object.entries(restoredSnapshot.sheetGridSizes)) {
        const target = document.sheets[id];
        if (!target) continue;
        if (gridSize.gridRows === undefined) {
          delete target.gridRows;
        } else {
          target.gridRows = gridSize.gridRows;
        }
        if (gridSize.gridCols === undefined) {
          delete target.gridCols;
        } else {
          target.gridCols = gridSize.gridCols;
        }
      }
    }, {
      dirtyPivotSourceRanges: [{
        sheetId: restoredSnapshot.sheetId,
        range: restoredSnapshot.range,
      }],
      formulaPlan: "rebuild",
    });
    return true;
  },

  createWorkbookDocument(this: WorkbookKernelContext): WorkbookDocument {
    const snapshot = cloneDocument(this.state);
    return {
      sheets: snapshot.sheets,
      sheetOrder: snapshot.sheetOrder,
      config: { ...snapshot.config },
      namedRanges: snapshot.namedRanges,
      tables: snapshot.tables,
      pivotSources: snapshot.pivotSources ?? {},
      pivotTables: createPersistedSpreadsheetPivotTables(snapshot.pivotTables),
      sheetObjects: snapshot.sheetObjects ?? {},
      locale: this.locale,
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
      customColors: [...this.customColors],
    };
  },

  createPersistedState(this: WorkbookKernelContext): PersistedState {
    return this.createWorkbookDocument();
  },

  updateDocument(this: WorkbookKernelContext, action: (document: SpreadsheetDocumentState) => void, options: DocumentMutationOptions = {}): void {
    action(this.state);
    if (options.formulaPlan === "rebuild") {
      this.rebuildFormulaPlan(this.state);
    }
    const shouldRecalc = options.recalc ?? true;
    if (shouldRecalc) {
      this.doRecalc(options.dirtyFormulaRoots);
    }
    let filtersChanged = false;
    if (options.reapplyFilters ?? true) {
      filtersChanged = this.reapplyFiltersForDocument(this.state);
    }
    if (filtersChanged) {
      this.doRecalc();
    }
    if (options.rebuildPivotResults) {
      this.pivotOrchestrator.rebuildResultStates();
      this.doRecalc();
    }
    const pivotSourceDirtiness = this.collectPivotSourceDirtiness(options);
    this.state = {
      ...this.state,
      sheets: { ...this.state.sheets },
      sheetOrder: [...this.state.sheetOrder],
      namedRanges: { ...this.state.namedRanges },
      tables: { ...this.state.tables },
      pivotSources: { ...this.state.pivotSources },
      pivotTables: { ...this.state.pivotTables },
      sheetObjects: { ...this.state.sheetObjects },
      config: { ...this.state.config },
    };
    this.notify();
    this.persistState();
    if (
      (options.refreshAutomaticPivotSources ?? true)
      && pivotSourceDirtiness
    ) {
      this.pivotOrchestrator.scheduleAutomaticSourcesRefresh(
        pivotSourceDirtiness,
        this.pivotComputationExecutor,
      );
    }
  },

  collectPivotSourceDirtiness(this: WorkbookKernelContext, options: DocumentMutationOptions): PivotSourceDirtiness | null {
    if (options.invalidateAllPivotSources) return { all: true };

    const cellKeys = new Set(options.dirtyPivotSourceCells ?? []);
    const pending = [...(options.dirtyFormulaRoots ?? [])];
    if (pending.length > 0 && (options.recalc ?? true)) {
      pending.push(...this.formulaRecalcPlan.volatileKeys);
    }
    const visitedFormulaKeys = new Set<string>();
    for (let index = 0; index < pending.length; index += 1) {
      const key = pending[index]!;
      if (visitedFormulaKeys.has(key)) continue;
      visitedFormulaKeys.add(key);
      cellKeys.add(key);
      for (const dependent of this.formulaRecalcPlan.dependents.get(key) ?? []) {
        if (!visitedFormulaKeys.has(dependent)) pending.push(dependent);
      }
    }

    const tableIds = new Set(options.dirtyPivotSourceTableIds ?? []);
    const ranges = options.dirtyPivotSourceRanges?.map((dirtyRange) => ({
      sheetId: dirtyRange.sheetId,
      range: {
        start: { ...dirtyRange.range.start },
        end: { ...dirtyRange.range.end },
      },
    })) ?? [];
    return cellKeys.size > 0 || tableIds.size > 0 || ranges.length > 0
      ? { cellKeys, tableIds, ranges }
      : null;
  },

  ensureGridSize(this: WorkbookKernelContext, rows: number, cols: number): boolean {
    const nextRows = normalizeGridDimension(rows, this.state.config.rows);
    const nextCols = normalizeGridDimension(cols, this.state.config.cols);
    if (
      nextRows <= this.state.config.rows
      && nextCols <= this.state.config.cols
    ) {
      return false;
    }

    this.updateDocument((document) => {
      for (const sheet of Object.values(document.sheets)) {
        sheet.gridRows = Math.max(
          normalizeGridDimension(sheet.gridRows, document.config.rows),
          nextRows,
        );
        sheet.gridCols = Math.max(
          normalizeGridDimension(sheet.gridCols, document.config.cols),
          nextCols,
        );
      }
      document.config = {
        rows: Math.max(document.config.rows, nextRows),
        cols: Math.max(document.config.cols, nextCols),
      };
    }, { recalc: false, reapplyFilters: false });

    return true;
  },

  getSheetGridSize(this: WorkbookKernelContext, sheetId: string): { rows: number; cols: number } {
    const sheet = this.state.sheets[sheetId];
    return {
      rows: normalizeGridDimension(sheet?.gridRows, this.state.config.rows),
      cols: normalizeGridDimension(sheet?.gridCols, this.state.config.cols),
    };
  },

  ensureSheetGridSize(this: WorkbookKernelContext, sheetId: string, rows: number, cols: number): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const current = this.getSheetGridSize(sheetId);
    const nextRows = normalizeGridDimension(rows, current.rows);
    const nextCols = normalizeGridDimension(cols, current.cols);
    if (nextRows <= current.rows && nextCols <= current.cols) return false;

    this.updateDocument((document) => {
      this.expandSheetGridSizeInDocument(document, sheetId, nextRows, nextCols);
    }, { recalc: false, reapplyFilters: false });

    return true;
  },

  expandSheetGridSizeInDocument(this: WorkbookKernelContext, document: SpreadsheetDocumentState, sheetId: string, rows: number, cols: number): boolean {
    const target = document.sheets[sheetId];
    if (!target) return false;
    const previousRows = document.config.rows;
    const previousCols = document.config.cols;
    const currentRows = normalizeGridDimension(target.gridRows, previousRows);
    const currentCols = normalizeGridDimension(target.gridCols, previousCols);
    const nextRows = normalizeGridDimension(rows, currentRows);
    const nextCols = normalizeGridDimension(cols, currentCols);
    if (nextRows <= currentRows && nextCols <= currentCols) return false;

    for (const candidate of Object.values(document.sheets)) {
      candidate.gridRows = normalizeGridDimension(candidate.gridRows, previousRows);
      candidate.gridCols = normalizeGridDimension(candidate.gridCols, previousCols);
    }
    target.gridRows = Math.max(target.gridRows ?? previousRows, nextRows);
    target.gridCols = Math.max(target.gridCols ?? previousCols, nextCols);
    document.config = {
      rows: Math.max(previousRows, target.gridRows),
      cols: Math.max(previousCols, target.gridCols),
    };
    return true;
  },

  notify(this: WorkbookKernelContext): void {
    this.invalidateDeletePlanningCaches();
    this.runtimeRevision += 1;
    for (const fn of this.listeners) {
      try {
        fn();
      } catch (error) {
        try {
          this.onListenerError(error);
        } catch (reportingError) {
          // A host reporter is itself observational. It must not prevent later
          // subscribers from observing an already committed workbook state.
          console.error("Workbook listener-error reporter failed.", reportingError);
        }
      }
    }
  },

  invalidateDeletePlanningCaches(this: WorkbookKernelContext): void {
    this.structuredReferenceOwnerIndexCache = null;
    this.deleteCellsAvailabilityCache.clear();
    this.deleteCellsAvailabilityCacheDocument = null;
    this.deleteCellsAvailabilityCacheRevision = -1;
  },

  resolveSheetCoord(this: WorkbookKernelContext, sheet: Worksheet | undefined, coord: CellCoord): CellCoord {
    return resolveMergeAnchor(sheet, coord);
  },

  createSheet(this: WorkbookKernelContext, id: string, name: string): Worksheet {
    return {
      id,
      name,
      visibility: "visible",
      showGridlines: true,
      gridRows: this.defaultGridRows,
      gridCols: this.defaultGridCols,
      cells: {},
      borderEdges: {},
      merges: {},
      columnWidths: {},
      rowHeights: {},
      hiddenColumns: {},
      hiddenRows: {},
      filteredRows: {},
      rowGroups: [],
      columnGroups: [],
      frozenRows: 0,
      frozenColumns: 0,
      printSettings: cloneWorksheetPrintSettings(DEFAULT_WORKSHEET_PRINT_SETTINGS),
    };
  },

  initState(this: WorkbookKernelContext, initialDocument?: WorkbookDocument): Pick<
    SpreadsheetDocumentState,
    | "sheets"
    | "sheetOrder"
    | "namedRanges"
    | "tables"
    | "pivotSources"
    | "pivotTables"
    | "sheetObjects"
  > & {
    config?: { rows?: number; cols?: number };
  } {
    const loadedDocument = initialDocument ?? this.persistence?.load() ?? null;
    if (loadedDocument) {
      validateRawWorkbookDocumentIdentities(loadedDocument, {
        functionRegistry: this.formulaFunctionRegistry,
      });
    }
    const persisted = loadedDocument
      ? cloneLoadedWorkbookDocument(loadedDocument)
      : null;
    if (persisted) {
      if (!this.hasConfiguredLocale) {
        this.locale = persisted.locale ? normalizeLocaleSetting(persisted.locale) : undefined;
      }
      if (!this.hasConfiguredFunctionLanguage) {
        this.functionLanguage = normalizeFunctionLanguageSetting(persisted.functionLanguage);
      }
      if (!this.hasConfiguredDateOrderPreference) {
        this.dateOrderPreference = persisted.dateOrderPreference ?? "browser";
      }
      if (!this.hasConfiguredDecimalSeparator) {
        this.decimalSeparator = normalizeSeparatorSetting(persisted.decimalSeparator);
      }
      if (!this.hasConfiguredThousandsSeparator) {
        this.thousandsSeparator = normalizeSeparatorSetting(persisted.thousandsSeparator);
      }
      if (!this.hasConfiguredCurrencySymbol) {
        this.currencySymbol = normalizeCurrencySetting(persisted.currencySymbol);
      }
      this.customColors = normalizeDocumentCustomColors(persisted.customColors);
      const persistedPrintLimits = {
        rows: normalizeGridDimension(persisted.config?.rows, DEFAULT_ROWS),
        cols: normalizeGridDimension(persisted.config?.cols, DEFAULT_COLS),
      };
      normalizeWorkbookSheetMetadata(
        persisted.sheets as Record<string, Worksheet>,
        persisted.sheetOrder,
        persistedPrintLimits,
      );
      for (const sheet of Object.values(persisted.sheets)) {
        sheet.borderEdges ??= {};
        sheet.merges ??= {};
        sheet.hiddenColumns ??= {};
        sheet.hiddenRows ??= {};
        sheet.filteredRows ??= {};
        sheet.rowGroups ??= [];
        sheet.columnGroups ??= [];
        sheet.printSettings = normalizeWorksheetPrintSettings(
          sheet.printSettings,
          persistedPrintLimits,
        );
        sheet.protection = normalizeWorksheetProtection(
          sheet.protection,
          persistedPrintLimits,
        );
        normalizeSheetCellFormats(sheet as Worksheet);
        this.normalizeSheetConditionalFormats(sheet as Worksheet, {
          functionRegistry: this.formulaFunctionRegistry,
        });
        sheet.dataValidationRules = normalizeDataValidationRules(
          sheet.dataValidationRules,
        );
        for (const cell of Object.values(sheet.cells)) {
          const persistedCell = cell as CellData;
          if (persistedCell.source && persistedCell.source.kind !== "formula") {
            refreshCommittedCellInput(
              persistedCell,
              this.locale,
              this.dateOrderPreference,
              this.decimalSeparator,
              this.functionLanguage,
              this.formulaFunctionRegistry,
            );
            continue;
          }

          parseInput(
            persistedCell,
            this.numericBackend,
            this.locale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.thousandsSeparator,
            this.functionLanguage,
            "canonical",
            this.formulaFunctionRegistry,
          );
        }
      }
      const restoredSheets = persisted.sheets as Record<string, Worksheet>;
      if (
        this.workbookName
        && hasWorksheetQualifierName(restoredSheets, this.workbookName)
      ) {
        this.workbookName = undefined;
      }
      const restoredNamedRanges: Record<string, NamedRange> = {};
      for (const [storageKey, namedRange] of Object.entries(persisted.namedRanges ?? {})) {
        validateNamedRangeStoreEntry(storageKey, namedRange, restoredSheets);
        restoredNamedRanges[storageKey] = {
          ...namedRange,
          start: { ...namedRange.start },
          end: { ...namedRange.end },
          ...(namedRange.scope?.kind === "worksheet"
            ? { scope: { kind: "worksheet", sheetId: namedRange.scope.sheetId } }
            : namedRange.scope?.kind === "workbook"
              ? { scope: { kind: "workbook" } }
              : {}),
          ...(namedRange.source ? { source: { ...namedRange.source } } : {}),
          ...(namedRange.baseCell ? { baseCell: { ...namedRange.baseCell } } : {}),
        };
      }
      const restoredTables = cloneSpreadsheetTables(persisted.tables);
      const restoredPivotSources = clonePivotSources(persisted.pivotSources);
      const restoredPivotTables = restorePersistedSpreadsheetPivotTables(
        persisted.pivotTables,
      );
      const restoredSheetObjects = cloneSheetObjects(persisted.sheetObjects);
      validateDocumentSnapshotEnvelope({
        sheets: restoredSheets,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
        pivotSources: restoredPivotSources,
        pivotTables: restoredPivotTables,
        sheetObjects: restoredSheetObjects,
        config: persistedPrintLimits,
      });
      validateWorkbookDocumentInvariants({
        sheets: restoredSheets,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
        pivotSources: restoredPivotSources,
        pivotTables: restoredPivotTables,
        sheetObjects: restoredSheetObjects,
        config: persistedPrintLimits,
      });
      this.rebuildFormulaPlan({
        sheets: restoredSheets,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
      });
      this.formulaRecalcPlan = recalculate(
        restoredSheets,
        persisted.sheetOrder,
        this.numericBackend,
        {
          locale: this.locale,
          dateOrderPreference: this.dateOrderPreference,
          decimalSeparator: this.decimalSeparator,
          thousandsSeparator: this.thousandsSeparator,
          namedRanges: restoredNamedRanges,
          tables: restoredTables,
          formulaPlan: this.formulaRecalcPlan,
          functionRegistry: this.formulaFunctionRegistry,
          workbookName: this.workbookName,
        },
      );
      this.reapplyFiltersForDocument({
        sheets: restoredSheets,
        tables: restoredTables,
      });
      this.sheetCounter = persisted.sheetOrder.reduce((maxId, sheetId) => {
        const ordinal = getGeneratedIdOrdinal(sheetId, "sheet_");
        return ordinal === null ? maxId : Math.max(maxId, ordinal);
      }, 0);
      return {
        sheets: persisted.sheets as Record<string, Worksheet>,
        sheetOrder: persisted.sheetOrder,
        namedRanges: restoredNamedRanges,
        tables: restoredTables,
        pivotSources: restoredPivotSources,
        pivotTables: restoredPivotTables,
        sheetObjects: restoredSheetObjects,
        config: persisted.config,
      };
    }

    this.customColors = [];
    const id = this.nextSheetId();
    const name = nextDefaultSheetName({}, 1, this.workbookName);
    this.formulaRecalcPlan = createEmptyFormulaRecalcPlan();
    return {
      sheets: { [id]: this.createSheet(id, name) },
      sheetOrder: [id],
      namedRanges: {},
      tables: {},
      pivotSources: {},
      pivotTables: {},
      sheetObjects: {},
    };
  },

  persistState(this: WorkbookKernelContext): void {
    if (!this.persistence) return;
    if (this.persistence.scheduleSave) {
      this.persistence.scheduleSave(() => this.createPersistedState());
      return;
    }
    this.persistence.save(this.createPersistedState());
  },

  doRecalc(this: WorkbookKernelContext, dirtyRoots?: Iterable<string>): void {
    this.formulaRecalcPlan = recalculate(this.state.sheets, this.state.sheetOrder, this.numericBackend, {
      locale: this.locale,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      namedRanges: this.state.namedRanges,
      tables: this.state.tables,
      formulaPlan: this.formulaRecalcPlan,
      dirtyRoots,
      functionRegistry: this.formulaFunctionRegistry,
      workbookName: this.workbookName,
      virtualCellProvider: {
        getCellData: (sheetId, row, col) => (
          this.getPivotGeneratedCellData(sheetId, row, col)
        ),
      },
      resolvePivotData: (request) => this.resolveFormulaPivotData(request),
    });
  },

  resolveFormulaPivotData(this: WorkbookKernelContext, request: FormulaPivotDataRequest): CellValue {
    const sheetId = this.state.sheets[request.pivotTable.sheet]
      ? request.pivotTable.sheet
      : Object.values(this.state.sheets).find(
          (sheet) => sheet.name === request.pivotTable.sheet,
        )?.id;
    if (!sheetId) return new SpreadsheetError(ErrorType.REF);

    const result = this.getPivotTableDataAtCell(
      sheetId,
      request.pivotTable.row,
      request.pivotTable.col,
      {
        dataField: request.dataField,
        items: request.items,
      },
    );
    if (result.ok) return result.value;

    const isFieldError = result.error.code === "unknownField"
      || result.error.code === "ambiguousField"
      || result.error.code === "duplicateField";
    return new SpreadsheetError(
      isFieldError ? ErrorType.VALUE : ErrorType.REF,
      result.error.message,
    );
  },

  getNumericBackend(this: WorkbookKernelContext): NumericBackend {
    return this.numericBackend;
  },

  getLocale(this: WorkbookKernelContext): string | undefined {
    return this.locale;
  },

  getWorkbookName(this: WorkbookKernelContext): string | undefined {
    return this.workbookName;
  },

  setWorkbookName(this: WorkbookKernelContext, name: string | null | undefined): boolean {
    const nextName = name?.trim() || undefined;
    if (nextName === this.workbookName) return false;
    if (nextName && hasWorksheetQualifierName(this.state.sheets, nextName)) {
      return false;
    }
    const previousName = this.workbookName;
    this.workbookName = nextName;

    if (previousName && nextName) {
      const previousKey = normalizeNamedRangeKey(previousName);
      const qualifierResolvesToWorksheet = Object.values(this.state.sheets).some(
        (sheet) => normalizeNamedRangeKey(sheet.name) === previousKey,
      );
      if (!qualifierResolvesToWorksheet) {
        this.updateDocument((document) => {
          const rewriteFormula = (formula: string): string => (
            renameNamedRangeQualifierRefsInFormula(
              formula,
              previousName,
              nextName,
              {
                locale: this.locale,
                decimalSeparator: this.decimalSeparator,
                functionRegistry: this.formulaFunctionRegistry,
                shouldRename: ({ name: referencedName }) => Boolean(
                  document.namedRanges[getNamedRangeStorageKey(referencedName)],
                ),
              },
            )
          );

          for (const definedName of Object.values(document.namedRanges)) {
            if (definedName.refersTo) {
              definedName.refersTo = rewriteFormula(definedName.refersTo);
            }
          }

          for (const sheet of Object.values(document.sheets)) {
            for (const cell of Object.values(sheet.cells)) {
              const nextInput = rewriteFormula(cell.input);
              if (nextInput === cell.input) continue;
              cell.input = nextInput;
              parseInput(
                cell,
                this.numericBackend,
                this.locale,
                this.dateOrderPreference,
                this.decimalSeparator,
                this.thousandsSeparator,
                this.functionLanguage,
                "canonical",
                this.formulaFunctionRegistry,
              );
            }

            for (const rule of sheet.dataValidationRules ?? []) {
              if (rule.condition.kind === "customFormula") {
                rule.condition.formula = rewriteFormula(rule.condition.formula);
              } else if (rule.condition.kind === "number") {
                rule.condition.operand = rewriteFormulaOperand(
                  rule.condition.operand,
                  rewriteFormula,
                );
                if (rule.condition.operand2) {
                  rule.condition.operand2 = rewriteFormulaOperand(
                    rule.condition.operand2,
                    rewriteFormula,
                  );
                }
              }
            }

            if (sheet.conditionalFormats) {
              sheet.conditionalFormats = sheet.conditionalFormats.map((rule) => ({
                ...rule,
                condition: rewriteConditionalFormatConditionFormulas(
                  rule.condition,
                  rewriteFormula,
                ),
              }));
            }
          }

          for (const table of Object.values(document.tables)) {
            for (const column of table.columns) {
              if (column.calculatedFormula) {
                column.calculatedFormula = rewriteFormula(column.calculatedFormula);
              }
              if (column.total?.customFormula) {
                column.total = {
                  ...column.total,
                  customFormula: rewriteFormula(column.total.customFormula),
                };
              }
            }
          }
        }, { formulaPlan: "rebuild", invalidateAllPivotSources: true });
        return true;
      }
    }

    this.rebuildFormulaPlan(this.state);
    this.doRecalc();
    this.notify();
    return true;
  },

  getFunctionLanguage(this: WorkbookKernelContext): FormulaLanguageSetting {
    return this.functionLanguage;
  },

  getResolvedFunctionLanguage(this: WorkbookKernelContext) {
    return resolveFormulaLocale({
      locale: this.locale,
      functionLanguage: this.functionLanguage,
    });
  },

  getDateOrderPreference(this: WorkbookKernelContext): DateOrderPreference {
    return this.dateOrderPreference;
  },

  getSettings(this: WorkbookKernelContext): SpreadsheetSettings {
    return {
      locale: this.locale ?? normalizeLocaleSetting(undefined),
      functionLanguage: this.functionLanguage,
      dateOrderPreference: this.dateOrderPreference,
      decimalSeparator: this.decimalSeparator,
      thousandsSeparator: this.thousandsSeparator,
      currencySymbol: this.currencySymbol,
    };
  },

  getCustomColors(this: WorkbookKernelContext): string[] {
    return [...this.customColors];
  },

  getFormulaFunctionRegistry(this: WorkbookKernelContext): FormulaFunctionRegistry {
    return this.formulaFunctionRegistry;
  },

  setFormulaFunctionPacks(this: WorkbookKernelContext, packs: readonly FormulaFunctionPack[]): void {
    const ownedPacks = cloneOwnedFormulaFunctionPacks(packs);
    if (areFormulaFunctionPacksSemanticallyEqual(ownedPacks, this.formulaFunctionPacks)) return;

    const nextRegistry = this.createFormulaFunctionRegistry(ownedPacks);
    this.formulaFunctionPacks = ownedPacks;
    this.formulaFunctionRegistry = nextRegistry;
    this.updateDocument((document) => {
      this.refreshDocumentFormulaRegistry(document);
      this.rebuildFormulaPlan(document);
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });
  },

  rememberCustomColor(this: WorkbookKernelContext, color: string): void {
    const nextCustomColors = rememberDocumentCustomColor(this.customColors, color);
    if (
      nextCustomColors.length === this.customColors.length
      && nextCustomColors.every((value, index) => value === this.customColors[index])
    ) {
      return;
    }

    this.customColors = nextCustomColors;
    this.notify();
    this.persistState();
  },

  setSettings(this: WorkbookKernelContext, settings: Partial<SpreadsheetSettings>): void {
    const nextLocale = settings.locale === undefined
      ? this.locale
      : normalizeLocaleSetting(settings.locale);
    const nextFunctionLanguage = settings.functionLanguage === undefined
      ? this.functionLanguage
      : normalizeFunctionLanguageSetting(settings.functionLanguage);
    const nextDateOrderPreference = settings.dateOrderPreference ?? this.dateOrderPreference;
    const nextDecimalSeparator = settings.decimalSeparator === undefined
      ? this.decimalSeparator
      : normalizeSeparatorSetting(settings.decimalSeparator);
    const nextThousandsSeparator = settings.thousandsSeparator === undefined
      ? this.thousandsSeparator
      : normalizeSeparatorSetting(settings.thousandsSeparator);
    const nextCurrencySymbol = settings.currencySymbol === undefined
      ? this.currencySymbol
      : normalizeCurrencySetting(settings.currencySymbol);

    if (
      this.locale === nextLocale &&
      this.functionLanguage === nextFunctionLanguage &&
      this.dateOrderPreference === nextDateOrderPreference &&
      this.decimalSeparator === nextDecimalSeparator &&
      this.thousandsSeparator === nextThousandsSeparator &&
      this.currencySymbol === nextCurrencySymbol
    ) {
      return;
    }

    this.locale = nextLocale;
    this.functionLanguage = nextFunctionLanguage;
    this.dateOrderPreference = nextDateOrderPreference;
    this.decimalSeparator = nextDecimalSeparator;
    this.thousandsSeparator = nextThousandsSeparator;
    this.currencySymbol = nextCurrencySymbol;

    this.updateDocument((document) => {
      for (const sheet of Object.values(document.sheets)) {
        for (const cell of Object.values(sheet.cells)) {
          if (!cell.source || cell.source.kind === "text" || cell.source.kind === "formula") {
            continue;
          }

          refreshCommittedCellInput(
            cell,
            nextLocale,
            this.dateOrderPreference,
            this.decimalSeparator,
            this.functionLanguage,
            this.formulaFunctionRegistry,
          );
        }
      }
    }, { formulaPlan: "preserve", invalidateAllPivotSources: true });
  },

  setDateOrderPreference(this: WorkbookKernelContext, dateOrderPreference: DateOrderPreference): void {
    this.setSettings({ dateOrderPreference });
  },

  rebuildFormulaPlan(this: WorkbookKernelContext, document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">): void {
    this.formulaRecalcPlan = rebuildFormulaRecalcPlan(
      document.sheets,
      document.sheetOrder,
      document.namedRanges,
      this.formulaFunctionRegistry,
      document.tables,
      this.workbookName,
    );
  },

  syncFormulaPlanCell(this: WorkbookKernelContext, document: Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder" | "namedRanges" | "tables">, sheetId: string, coord: string): void {
    syncFormulaRecalcPlanCell(
      this.formulaRecalcPlan,
      document.sheets,
      document.sheetOrder,
      document.namedRanges,
      document.tables,
      sheetId,
      coord,
      this.formulaFunctionRegistry,
      this.workbookName,
    );
  },

  createFormulaFunctionRegistry(this: WorkbookKernelContext, packs: readonly FormulaFunctionPack[]): FormulaFunctionRegistry {
    return createFormulaFunctionRegistry(packs, {
      includeDefaultPacks: this.includeDefaultFormulaFunctionPacks,
    });
  },

  refreshDocumentFormulaRegistry(this: WorkbookKernelContext, document: SpreadsheetDocumentState): void {
    for (const sheet of Object.values(document.sheets)) {
      normalizeSheetConditionalFormats(sheet, {
        functionRegistry: this.formulaFunctionRegistry,
      });
      for (const cell of Object.values(sheet.cells)) {
        if (!isFormulaInput(cell.input)) continue;
        parseInput(
          cell,
          this.numericBackend,
          this.locale,
          this.dateOrderPreference,
          this.decimalSeparator,
          this.thousandsSeparator,
          this.functionLanguage,
          "canonical",
          this.formulaFunctionRegistry,
        );
      }
    }
  },

  syncNextBorderWriteOrder(this: WorkbookKernelContext): void {
    let maxOrder = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const edge of Object.values(sheet.borderEdges)) {
        const normalized = normalizeBorderEdge(edge);
        maxOrder = Math.max(
          maxOrder,
          normalized.start?.order ?? 0,
          normalized.end?.order ?? 0,
        );
      }
    }
    this.nextBorderWriteOrder = maxOrder + 1;
  },

  nextConditionalFormatRuleId(this: WorkbookKernelContext): string {
    this.conditionalFormatCounter = nextGeneratedIdOrdinal(
      this.conditionalFormatCounter,
      "Conditional-format",
    );
    return `cf-${this.conditionalFormatCounter}`;
  },

  planConditionalFormatRuleIds(this: WorkbookKernelContext, count: number): GeneratedIdReservation {
    return planGeneratedIds(
      this.conditionalFormatCounter,
      count,
      "cf-",
      "Conditional-format",
    );
  },

  commitConditionalFormatRuleIds(this: WorkbookKernelContext, reservation: GeneratedIdReservation): void {
    this.conditionalFormatCounter = Math.max(
      this.conditionalFormatCounter,
      reservation.nextCounter,
    );
  },

  syncConditionalFormatCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const rule of sheet.conditionalFormats ?? []) {
        const ordinal = getGeneratedIdOrdinal(rule.id, "cf-");
        if (ordinal !== null) maxId = Math.max(maxId, ordinal);
      }
    }
    this.conditionalFormatCounter = Math.max(this.conditionalFormatCounter, maxId);
  },

  nextDataValidationId(this: WorkbookKernelContext): string {
    this.dataValidationCounter = nextGeneratedIdOrdinal(
      this.dataValidationCounter,
      "Data-validation",
    );
    return `dv-${this.dataValidationCounter}`;
  },

  syncDataValidationCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const sheet of Object.values(this.state.sheets)) {
      for (const rule of sheet.dataValidationRules ?? []) {
        const ordinal = getGeneratedIdOrdinal(rule.id, "dv-");
        if (ordinal !== null) maxId = Math.max(maxId, ordinal);
      }
    }
    this.dataValidationCounter = Math.max(this.dataValidationCounter, maxId);
  },

  syncTableCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const table of Object.values(this.state.tables)) {
      const ordinal = getGeneratedIdOrdinal(table.id, "table_");
      if (ordinal !== null) maxId = Math.max(maxId, ordinal);
    }
    this.tableCounter = Math.max(this.tableCounter, maxId);
  },

  nextSheetObjectId(this: WorkbookKernelContext): string {
    this.sheetObjectCounter = nextGeneratedIdOrdinal(
      this.sheetObjectCounter,
      "Sheet-object",
    );
    return `sheet-object-${this.sheetObjectCounter}`;
  },

  syncSheetObjectCounter(this: WorkbookKernelContext): void {
    let maxId = 0;
    for (const object of Object.values(this.state.sheetObjects)) {
      const ordinal = getGeneratedIdOrdinal(object.id, "sheet-object-");
      if (ordinal !== null) maxId = Math.max(maxId, ordinal);
    }
    this.sheetObjectCounter = Math.max(this.sheetObjectCounter, maxId);
  },

  getNextSheetObjectZIndex(this: WorkbookKernelContext, sheetId: string): number {
    let maxZIndex = 0;
    for (const object of Object.values(this.state.sheetObjects)) {
      if (object.sheetId !== sheetId) continue;
      maxZIndex = Math.max(maxZIndex, object.zIndex);
    }
    if (!Number.isSafeInteger(maxZIndex) || maxZIndex >= Number.MAX_SAFE_INTEGER) {
      throw new RangeError("Sheet-object z-index space is exhausted.");
    }
    return maxZIndex + 1;
  },
};
export type RuntimeMethods = typeof runtimeMethods;
