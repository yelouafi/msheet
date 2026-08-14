import { useCallback } from "react";
import type {
  SpreadsheetCellShiftDialogReadModel,
  SpreadsheetStructuralCommand,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

type CellShiftDialogMode = "delete" | "insert";

function getReadModel(mode: CellShiftDialogMode): SpreadsheetCellShiftDialogReadModel {
  const structural = getSpreadsheetSessionRuntimeBinding().session.structural;
  return mode === "insert"
    ? structural.getInsertCellsDialogReadModel()
    : structural.getDeleteCellsDialogReadModel();
}

export function useCellShiftDialogModel(mode: CellShiftDialogMode) {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getReadModel(mode),
  );
  const dispatchCommand = useCallback((command: Extract<
    SpreadsheetStructuralCommand,
    { kind: "deleteCells" | "insertCells" }
  >) => getSpreadsheetSessionRuntimeBinding().session.structural.execute(command), []);

  return {
    actions: { dispatchCommand },
    viewModel,
  };
}
