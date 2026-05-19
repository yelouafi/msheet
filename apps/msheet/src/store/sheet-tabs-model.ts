import type { SpreadsheetSheetTabCommand } from "@msheet/session";
import {
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
} from "./spreadsheet-runtime";

export interface SheetTabViewModel {
  id: string;
  name: string;
}

export interface SheetTabsViewModel {
  activeSheetId: string;
  sheetNames: SheetTabViewModel[];
}

export interface SheetTabsActions {
  dispatchCommand: (command: SpreadsheetSheetTabCommand) => boolean;
}

export interface SheetTabsModel {
  actions: SheetTabsActions;
  viewModel: SheetTabsViewModel;
}

export function createSheetTabsViewModel(): SheetTabsViewModel {
  const { activeSheetId } = session.getState();
  const { sheetOrder, sheets } = session.getDocumentState();

  return {
    activeSheetId,
    sheetNames: sheetOrder.map((id) => ({
      id,
      name: sheets[id]?.name ?? id,
    })),
  };
}

export function subscribeSheetTabsViewModel(listener: () => void): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}

export function dispatchSheetTabCommand(command: SpreadsheetSheetTabCommand): boolean {
  return session.dispatchSheetTabCommand(command);
}

export const sheetTabsActions: SheetTabsActions = {
  dispatchCommand: dispatchSheetTabCommand,
};

export function createSheetTabsModel(): SheetTabsModel {
  return {
    actions: sheetTabsActions,
    viewModel: createSheetTabsViewModel(),
  };
}
