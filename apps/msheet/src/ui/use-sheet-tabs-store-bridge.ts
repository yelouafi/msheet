import {
  createSheetTabsModel,
  type SheetTabsModel,
} from "../store/sheet-tabs-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export type SheetTabsStoreBridge = SheetTabsModel;

export function useSheetTabsStoreBridge(): SheetTabsStoreBridge {
  useSpreadsheetStore();

  return createSheetTabsModel();
}
