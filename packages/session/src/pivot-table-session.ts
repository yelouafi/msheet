import {
  isSingleCellBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { isNumericValue } from "@msheet/core/numeric";
import { getSelectionBounds } from "@msheet/core/selection";
import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import {
  createPivotRangeSource,
  createPivotTableSource,
  PivotSourceResolutionError,
  type PivotAggregation,
  type PivotDefinition,
  type PivotGeneratedCellMatch,
  type PivotRefreshError,
  type PivotSource,
  type ResolvedPivotSource,
  type SpreadsheetPivotTable,
} from "@msheet/workbook";
import type { SessionKernel } from "./session-kernel";
import { findCurrentStructuredReferenceTable } from "./table-session";

export type SpreadsheetPivotTableInsertErrorCode =
  | "editing"
  | "invalidSelection"
  | "emptySource"
  | "invalidSource"
  | "creationFailed";

export type SpreadsheetPivotTableFieldArea =
  | "filters"
  | "columns"
  | "rows"
  | "values";

export interface SpreadsheetPivotTableInsertFieldReadModel {
  id: string;
  name: string;
  isNumeric: boolean;
  defaultAreas: readonly SpreadsheetPivotTableFieldArea[];
}

export interface SpreadsheetPivotTableInsertReadModel {
  canCreate: boolean;
  destination: "newSheet";
  source: {
    kind: "range" | "table";
    label: string;
  } | null;
  fields: readonly SpreadsheetPivotTableInsertFieldReadModel[];
  errorCode?: SpreadsheetPivotTableInsertErrorCode;
}

export interface SpreadsheetCreatePivotTableCommand {
  kind: "createPivotTableFromSelection";
  destination: "newSheet";
}

export type SpreadsheetCreatePivotTableResult =
  | {
      ok: true;
      pivotTable: SpreadsheetPivotTable;
      source: PivotSource;
    }
  | {
      ok: false;
      code: SpreadsheetPivotTableInsertErrorCode;
      error?: PivotRefreshError;
    };

export interface SpreadsheetPivotTableFieldReadModel {
  id: string;
  name: string;
  isNumeric: boolean;
}

export interface SpreadsheetPivotTableFieldAreaItemReadModel {
  id: string;
  fieldId: string;
  label: string;
  kind: "field" | "measure";
  aggregation?: PivotAggregation;
}

export interface SpreadsheetPivotTableFieldListReadModel {
  pivotTableId: string;
  name: string;
  sourceLabel: string;
  fields: readonly SpreadsheetPivotTableFieldReadModel[];
  areas: {
    filters: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
    columns: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
    rows: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
    values: readonly SpreadsheetPivotTableFieldAreaItemReadModel[];
  };
  selectedCell: {
    role: PivotGeneratedCellMatch["cell"]["role"];
    fieldId?: string;
    measureId?: string;
  };
}

export interface PivotTableSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface PivotTableSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  formulaAutocompleteIndex?: number;
  formulaRefAnchor?: CellCoord | null;
  formulaRefCurrent?: CellCoord | null;
  formulaRefInsertPos?: number;
  formulaRefLength?: number;
  formulaRefSheetId?: string | null;
  formulaSignatureOptionIndex?: number;
  selectedSheetObjectId?: string | null;
  selection?: SelectionState;
}

export interface PivotTableSessionContext
  extends SessionKernel<PivotTableSessionState, PivotTableSessionStatePatch> {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  resetEditingState(sheetId: string): PivotTableSessionStatePatch;
  setSelectionFocus(coord: CellCoord, sheetId: string): CellCoord;
}

export interface SpreadsheetPivotTableSessionApi {
  createFromSelection(): SpreadsheetCreatePivotTableResult;
  dispatchCreateCommand(command: unknown): SpreadsheetCreatePivotTableResult;
  getActivePivotTableId(): string | null;
  getFieldListReadModel(): SpreadsheetPivotTableFieldListReadModel | null;
  getInsertReadModel(): SpreadsheetPivotTableInsertReadModel;
}

interface PreparedPivotSource {
  source: PivotSource;
  resolved: ResolvedPivotSource;
  label: string;
}

type PreparePivotSourceResult =
  | { ok: true; prepared: PreparedPivotSource }
  | {
      ok: false;
      code: SpreadsheetPivotTableInsertErrorCode;
    };

interface PivotFieldProfile {
  id: string;
  name: string;
  isNumeric: boolean;
}

const FIRST_CELL: CellCoord = { row: 0, col: 0 };

export class PivotTableSessionFacet implements SpreadsheetPivotTableSessionApi {
  constructor(private readonly context: PivotTableSessionContext) {}

  getInsertReadModel(): SpreadsheetPivotTableInsertReadModel {
    const prepared = this.prepareSource();
    if (!prepared.ok) {
      return {
        canCreate: false,
        destination: "newSheet",
        source: null,
        fields: [],
        errorCode: prepared.code,
      };
    }

    const profiles = createFieldProfiles(prepared.prepared.resolved);
    const hasNumericField = profiles.some((field) => field.isNumeric);
    return {
      canCreate: true,
      destination: "newSheet",
      source: {
        kind: prepared.prepared.source.kind,
        label: prepared.prepared.label,
      },
      fields: profiles.map((field, index) => ({
        ...field,
        defaultAreas: field.isNumeric
          ? ["values"]
          : !hasNumericField && index === 0
            ? ["rows", "values"]
            : ["rows"],
      })),
    };
  }

  createFromSelection(): SpreadsheetCreatePivotTableResult {
    const prepared = this.prepareSource();
    if (!prepared.ok) {
      return { ok: false, code: prepared.code };
    }

    const definition = createInitialDefinition(prepared.prepared.resolved);
    const result = this.context.withDocumentHistoryResult(
      (): SpreadsheetCreatePivotTableResult => {
        const destinationSheetId = this.context.engine.addSheet();
        const source = this.context.engine.addPivotSource(prepared.prepared.source);
        if (!source) {
          this.context.engine.removeSheet(destinationSheetId);
          return { ok: false, code: "creationFailed" };
        }

        const created = this.context.engine.createPivotTable({
          sourceId: source.id,
          sheetId: destinationSheetId,
          anchor: FIRST_CELL,
          definition,
        });
        if (!created.ok) {
          this.context.engine.removePivotSource(source.id);
          this.context.engine.removeSheet(destinationSheetId);
          return {
            ok: false,
            code: "creationFailed",
            error: created.error,
          };
        }

        return {
          ok: true,
          pivotTable: created.pivotTable,
          source,
        };
      },
      (created) => created.ok,
    );

    if (!result.ok) return result;

    this.context.setSelectionFocus(FIRST_CELL, result.pivotTable.sheetId);
    this.context.setState({
      activeSheetId: result.pivotTable.sheetId,
      selection: this.context.buildSelectionState(
        FIRST_CELL,
        FIRST_CELL,
        result.pivotTable.sheetId,
      ),
      selectedSheetObjectId: null,
      ...this.context.resetEditingState(result.pivotTable.sheetId),
    });
    this.context.dismissClipboardOverlay();
    return result;
  }

  dispatchCreateCommand(command: unknown): SpreadsheetCreatePivotTableResult {
    if (!isSpreadsheetCreatePivotTableCommand(command)) {
      return { ok: false, code: "invalidSelection" };
    }
    return this.createFromSelection();
  }

  getActivePivotTableId(): string | null {
    return this.getActiveGeneratedCell()?.pivotTableId ?? null;
  }

  getFieldListReadModel(): SpreadsheetPivotTableFieldListReadModel | null {
    const match = this.getActiveGeneratedCell();
    if (!match) return null;

    const pivotTable = this.context.engine.getPivotTable(match.pivotTableId);
    if (!pivotTable) return null;
    const source = this.context.engine.getPivotSource(pivotTable.sourceId);
    if (!source) return null;

    let resolved: ResolvedPivotSource;
    try {
      resolved = this.context.engine.resolvePivotSource(source);
    } catch (error) {
      if (error instanceof PivotSourceResolutionError) return null;
      throw error;
    }

    const profiles = createFieldProfiles(resolved);
    const fieldById = new Map(profiles.map((field) => [field.id, field]));
    const fieldItem = (
      fieldId: string,
      id: string = fieldId,
    ): SpreadsheetPivotTableFieldAreaItemReadModel => ({
      id,
      fieldId,
      label: fieldById.get(fieldId)?.name ?? fieldId,
      kind: "field",
    });

    return {
      pivotTableId: pivotTable.id,
      name: pivotTable.name,
      sourceLabel: formatPivotSourceLabel(source, this.context.engine.getState()),
      fields: profiles,
      areas: {
        filters: pivotTable.definition.filters.map((filter) =>
          fieldItem(filter.fieldId, filter.id)
        ),
        columns: pivotTable.definition.columnFieldIds.map((fieldId) =>
          fieldItem(fieldId)
        ),
        rows: pivotTable.definition.rowFieldIds.map((fieldId) =>
          fieldItem(fieldId)
        ),
        values: pivotTable.definition.measures.map((measure) => ({
          id: measure.id,
          fieldId: measure.sourceFieldId,
          label: measure.caption,
          kind: "measure",
          aggregation: measure.summarizeBy,
        })),
      },
      selectedCell: {
        role: match.cell.role,
        ...(match.cell.fieldId ? { fieldId: match.cell.fieldId } : {}),
        ...(match.cell.measureId ? { measureId: match.cell.measureId } : {}),
      },
    };
  }

  private getActiveGeneratedCell(): PivotGeneratedCellMatch | null {
    const state = this.context.getState();
    if (state.editingCell) return null;
    return this.context.engine.getPivotGeneratedCell(
      state.activeSheetId,
      state.selection.activeCell.row,
      state.selection.activeCell.col,
    );
  }

  private prepareSource(): PreparePivotSourceResult {
    const state = this.context.getState();
    if (state.editingCell) return { ok: false, code: "editing" };
    if (state.selection.ranges.length !== 1) {
      return { ok: false, code: "invalidSelection" };
    }

    const sourceId = nextPivotSourceId(this.context.engine.getPivotSources());
    const document = this.context.engine.getState();
    const table = findCurrentStructuredReferenceTable(
      document.tables,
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
        ? this.context.engine.getCurrentRegion(
            state.activeSheetId,
            state.selection.activeCell,
          )
        : selectionBounds;
      if (!bounds) return { ok: false, code: "emptySource" };
      const hasHeaderValue = Array.from(
        { length: bounds.bottomRight.col - bounds.topLeft.col + 1 },
        (_, index) => bounds.topLeft.col + index,
      ).some((col) => {
        const cell = this.context.engine.getCellData(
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
      label = formatPivotSourceLabel(source, document);
    }

    try {
      const resolved = this.context.engine.resolvePivotSource(source);
      if (resolved.records.length === 0) {
        return { ok: false, code: "emptySource" };
      }
      return {
        ok: true,
        prepared: {
          source,
          resolved,
          label,
        },
      };
    } catch (error) {
      if (error instanceof PivotSourceResolutionError) {
        return { ok: false, code: "invalidSource" };
      }
      throw error;
    }
  }
}

export function isSpreadsheetCreatePivotTableCommand(
  command: unknown,
): command is SpreadsheetCreatePivotTableCommand {
  return !!command
    && typeof command === "object"
    && "kind" in command
    && command.kind === "createPivotTableFromSelection"
    && "destination" in command
    && command.destination === "newSheet";
}

function createFieldProfiles(
  resolved: ResolvedPivotSource,
): PivotFieldProfile[] {
  return resolved.fields.map((field) => {
    const populatedValues = resolved.records
      .map((record) => record[field.id])
      .filter((value) => value !== null && value !== undefined);
    return {
      id: field.id,
      name: field.name,
      isNumeric: populatedValues.length > 0
        && populatedValues.every(isNumericValue),
    };
  });
}

function createInitialDefinition(
  resolved: ResolvedPivotSource,
): PivotDefinition {
  const fields = createFieldProfiles(resolved);
  const numericFields = fields.filter((field) => field.isNumeric);
  const valueFields = numericFields.length > 0 ? numericFields : fields.slice(0, 1);

  return {
    rowFieldIds: fields
      .filter((field) => !field.isNumeric)
      .map((field) => field.id),
    columnFieldIds: [],
    filters: [],
    measures: valueFields.map((field, index) => {
      const summarizeBy: PivotAggregation = field.isNumeric ? "sum" : "count";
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

function nextPivotSourceId(
  sources: Record<string, PivotSource>,
): string {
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

function formatPivotSourceLabel(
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
