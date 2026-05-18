import { session } from "./spreadsheet-runtime";

export interface SheetTabViewModel {
  id: string;
  name: string;
}

export interface SheetTabsViewModel {
  activeSheetId: string;
  sheetNames: SheetTabViewModel[];
}

export interface SheetTabsActions {
  addSheet: () => void;
  removeSheet: (sheetId: string) => void;
  renameSheet: (sheetId: string, name: string) => void;
  setActiveSheet: (sheetId: string) => void;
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

export function addSheet(): void {
  session.addSheet();
  session.dismissClipboardOverlay();
}

export function removeSheet(sheetId: string): void {
  session.removeSheet(sheetId);
  session.dismissClipboardOverlay();
}

export function renameSheet(sheetId: string, name: string): void {
  session.renameSheet(sheetId, name);
  session.dismissClipboardOverlay();
}

export function setActiveSheet(sheetId: string): void {
  session.setActiveSheet(sheetId);
}

export const sheetTabsActions: SheetTabsActions = {
  addSheet,
  removeSheet,
  renameSheet,
  setActiveSheet,
};

export function createSheetTabsModel(): SheetTabsModel {
  return {
    actions: sheetTabsActions,
    viewModel: createSheetTabsViewModel(),
  };
}
