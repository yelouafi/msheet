import {
  createConditionalFormatPanelViewModel,
  subscribeConditionalFormatPanelViewModel,
  type ConditionalFormatPanelModel,
} from "../store/conditional-format-panel-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export type ConditionalFormatPanelModelStoreBridge = ConditionalFormatPanelModel;

export function useConditionalFormatPanelModelStoreBridge(): ConditionalFormatPanelModelStoreBridge {
  const viewModel = useFocusedExternalModel(
    subscribeConditionalFormatPanelViewModel,
    createConditionalFormatPanelViewModel,
  );

  return {
    viewModel,
  };
}
