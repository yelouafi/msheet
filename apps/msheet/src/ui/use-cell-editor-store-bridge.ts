import {
  cellEditorActions,
  subscribeCellEditorViewModel,
  createCellEditorViewModel,
} from "../store/cell-editor-model";
import type { CellEditorModel } from "../store/cell-editor-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export function useCellEditorStoreBridge(): CellEditorModel {
  const viewModel = useFocusedExternalModel(
    subscribeCellEditorViewModel,
    createCellEditorViewModel,
  );

  return {
    actions: cellEditorActions,
    viewModel,
  };
}
