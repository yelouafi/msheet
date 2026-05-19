import {
  createFormulaBarViewModel,
  formulaBarActions,
  subscribeFormulaBarViewModel,
} from "../store/formula-bar-model";
import type { FormulaBarModel } from "../store/formula-bar-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export function useFormulaBarStoreBridge(): FormulaBarModel {
  const viewModel = useFocusedExternalModel(
    subscribeFormulaBarViewModel,
    createFormulaBarViewModel,
  );

  return {
    actions: formulaBarActions,
    viewModel,
  };
}
