import {
  useCellData,
  useIsActiveCell,
  useIsSelected,
} from "../store/selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellData } from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export type CellRendererDisplaySettings = Pick<
  SpreadsheetStoreState,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export interface CellRendererStoreBridge {
  cell: CellData | undefined;
  displaySettings: CellRendererDisplaySettings;
  isActive: boolean;
  isEditing: boolean;
  isSelected: boolean;
}

export function useCellRendererStoreBridge(row: number, col: number): CellRendererStoreBridge {
  const cell = useCellData(row, col);
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const isActive = useIsActiveCell(row, col);
  const isSelected = useIsSelected(row, col);
  const isEditing = useSpreadsheetStore((state) =>
    state.editingCell !== null &&
    state.editingCell.row === row &&
    state.editingCell.col === col
  );

  return {
    cell,
    displaySettings: {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    },
    isActive,
    isEditing,
    isSelected,
  };
}
