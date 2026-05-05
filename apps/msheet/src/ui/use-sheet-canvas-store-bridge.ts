import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export interface SheetCanvasCellReader {
  createReadContext: typeof createGridCellReadContext;
  getCellReadModel: typeof getGridCellReadModel;
  getCellReadModels: typeof getGridCellReadModels;
}

export type SheetCanvasDisplaySettings = Pick<
  ReturnType<typeof useSpreadsheetStore.getState>,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

export function useSheetCanvasStoreBridge(): {
  cellReader: SheetCanvasCellReader;
  displaySettings: SheetCanvasDisplaySettings;
} {
  const {
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = useSpreadsheetStore();
  const cellReader = useMemo<SheetCanvasCellReader>(
    () => ({
      createReadContext: createGridCellReadContext,
      getCellReadModel: getGridCellReadModel,
      getCellReadModels: getGridCellReadModels,
    }),
    [],
  );

  return {
    cellReader,
    displaySettings: {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    },
  };
}
