import {
  createSheetTabsViewModel,
  sheetTabsActions,
  subscribeSheetTabsViewModel,
  type SheetTabsModel,
} from "../store/sheet-tabs-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export type SheetTabsStoreBridge = SheetTabsModel;

export function useSheetTabsStoreBridge(): SheetTabsStoreBridge {
  const viewModel = useFocusedExternalModel(
    subscribeSheetTabsViewModel,
    createSheetTabsViewModel,
  );

  return {
    actions: sheetTabsActions,
    viewModel,
  };
}
