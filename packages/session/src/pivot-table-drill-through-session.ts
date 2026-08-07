import { isNumericValue } from "@msheet/core/numeric";
import type { CellCoord, CellSource, CellValue } from "@msheet/core/types";
import type {
  CellWrite,
  PivotDrillThroughField,
  PivotGeneratedCellMatch,
} from "@msheet/workbook";
import { cellValueToClipboardText } from "./clipboard";
import type {
  PivotTableSessionContext,
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableCommandResult,
  SpreadsheetPivotTableShowDetailsReadModel,
} from "./pivot-table-session";

const FIRST_CELL: CellCoord = { row: 0, col: 0 };

type ShowDetailsCommand = Extract<
  SpreadsheetPivotTableCommand,
  { kind: "showPivotTableDetails" }
>;

export function createPivotTableShowDetailsReadModel(
  context: PivotTableSessionContext,
  match: PivotGeneratedCellMatch | null,
): SpreadsheetPivotTableShowDetailsReadModel | null {
  const state = context.getState();
  if (state.editingCell || !match) return null;
  const canShowDetails = context.engine.canShowPivotTableDetailsAtCell(
    state.activeSheetId,
    state.selection.activeCell.row,
    state.selection.activeCell.col,
  );
  if (!canShowDetails) return null;
  return {
    command: {
      kind: "showPivotTableDetails",
      pivotTableId: match.pivotTableId,
      sheetId: state.activeSheetId,
      row: state.selection.activeCell.row,
      col: state.selection.activeCell.col,
    },
  };
}

/** Materializes Show Details and owns the resulting session navigation lifecycle. */
export function dispatchPivotTableShowDetailsCommand(
  context: PivotTableSessionContext,
  pivotTableId: string,
  command: ShowDetailsCommand,
): SpreadsheetPivotTableCommandResult {
  const details = context.engine.getPivotTableDetailsAtCell(
    command.sheetId,
    command.row,
    command.col,
  );
  if (!details.ok || details.pivotTableId !== pivotTableId) {
    return { ok: false, code: "detailsUnavailable" };
  }
  const result = context.withDocumentHistoryResult(
    (): SpreadsheetPivotTableCommandResult => {
      const destinationSheetId = context.engine.addSheet();
      context.engine.ensureSheetGridSize(
        destinationSheetId,
        details.records.length + 1,
        details.fields.length,
      );
      context.engine.writeCells(createPivotDetailsCellWrites(
        destinationSheetId,
        details.fields,
        details.records.map((record) => record.values),
      ));
      return {
        ok: true,
        changed: true,
        pivotTableId,
        destinationSheetId,
        recordCount: details.records.length,
      };
    },
    (commandResult) => commandResult.ok && commandResult.changed,
  );
  if (!result.ok || !result.destinationSheetId) {
    return result.ok ? { ok: false, code: "detailsFailed" } : result;
  }
  context.setSelectionFocus(FIRST_CELL, result.destinationSheetId);
  context.setState({
    activeSheetId: result.destinationSheetId,
    selection: context.buildSelectionState(
      FIRST_CELL,
      FIRST_CELL,
      result.destinationSheetId,
    ),
    selectedSheetObjectId: null,
    ...context.resetEditingState(result.destinationSheetId),
  });
  context.dismissClipboardOverlay();
  return result;
}

function createPivotDetailsCellWrites(
  sheetId: string,
  fields: readonly PivotDrillThroughField[],
  records: readonly (readonly CellValue[])[],
): CellWrite[] {
  const writes: CellWrite[] = fields.map((field, col): CellWrite => ({
    kind: "literal-value",
    sheetId,
    row: 0,
    col,
    input: field.name,
    value: field.name,
    source: { kind: "text" },
    format: { bold: true },
  }));
  records.forEach((record, rowIndex) => {
    fields.forEach((field, col) => {
      const value = record[col] ?? null;
      const input = cellValueToClipboardText(value);
      const source = createPivotDetailCellSource(field, value, input);
      writes.push({
        kind: "literal-value",
        sheetId,
        row: rowIndex + 1,
        col,
        input,
        value,
        ...(source ? { source } : {}),
      });
    });
  });
  return writes;
}

function createPivotDetailCellSource(
  field: PivotDrillThroughField,
  value: CellValue,
  input: string,
): Exclude<CellSource, { kind: "formula" }> | undefined {
  if (value === null || typeof value === "object" && !isNumericValue(value)) {
    return undefined;
  }
  if (typeof value === "string") return { kind: "text" };
  if (typeof value === "boolean") return { kind: "boolean" };
  if (field.kind === "date" || field.kind === "date-time" || field.kind === "time") {
    return { kind: "temporal", temporalKind: field.kind };
  }
  const fractionDigits = input.match(/\.(\d+)/)?.[1]?.length ?? 0;
  return { kind: "number", fractionDigits, isPercent: false };
}
