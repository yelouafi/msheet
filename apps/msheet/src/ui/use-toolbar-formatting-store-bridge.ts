import { useCallback, useMemo } from "react";
import {
  useActiveCellFormat,
  useActiveCellInput,
  useActiveCellLabel,
  useActiveCellValue,
} from "../store/toolbar-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { CELL_TEXT_SIZE } from "./cell-text-layout";
import type {
  CellData,
  CellFormat,
  CellWrapStyle,
  SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;
type ActiveCellFormat = CellFormat | undefined;

export interface ToolbarFormattingStoreBridge {
  activeCellData: CellData | undefined;
  activeCellFormat: ActiveCellFormat;
  activeCellLabel: string;
  currencySymbol: SpreadsheetSettings["currencySymbol"];
  customColors: SpreadsheetStoreState["customColors"];
  currentDisplayFormat: string | undefined;
  currentFontFamily: string | undefined;
  currentFontSize: number;
  currentWrapStyle: CellWrapStyle;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: SpreadsheetSettings["decimalSeparator"];
  formatSelectedCells: SpreadsheetStoreState["formatSelectedCells"];
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  locale: SpreadsheetSettings["locale"];
  rememberCustomColor: SpreadsheetStoreState["rememberCustomColor"];
  thousandsSeparator: SpreadsheetSettings["thousandsSeparator"];
}

export function useToolbarFormattingStoreBridge(): ToolbarFormattingStoreBridge {
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((state) => state.currencySymbol);
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const rawFormatSelectedCells = useSpreadsheetStore((state) => state.formatSelectedCells);
  const customColors = useSpreadsheetStore((state) => state.customColors);
  const rememberCustomColor = useSpreadsheetStore((state) => state.rememberCustomColor);
  const returnFocusToGrid = useGridFocusReturn();
  const activeCellLabel = useActiveCellLabel();
  const activeCellInput = useActiveCellInput();
  const activeCellValue = useActiveCellValue();
  const activeCellFormat = useActiveCellFormat();
  const activeCellData = useMemo<CellData | undefined>(() => {
    if (activeCellInput === "" && activeCellValue === null && !activeCellFormat) {
      return undefined;
    }

    return {
      input: activeCellInput,
      value: activeCellValue,
      ...(activeCellFormat ? { format: activeCellFormat } : {}),
    };
  }, [activeCellInput, activeCellValue, activeCellFormat]);
  const formatSelectedCells = useCallback<ToolbarFormattingStoreBridge["formatSelectedCells"]>(
    (format) => {
      rawFormatSelectedCells(format);
      returnFocusToGrid();
    },
    [rawFormatSelectedCells, returnFocusToGrid],
  );

  return {
    activeCellData,
    activeCellFormat,
    activeCellLabel,
    currencySymbol,
    customColors,
    currentDisplayFormat: activeCellFormat?.displayFormat,
    currentFontFamily: activeCellFormat?.fontFamily,
    currentFontSize: activeCellFormat?.fontSize ?? CELL_TEXT_SIZE,
    currentWrapStyle: activeCellFormat?.wrapStyle ?? "overflow",
    dateOrderPreference,
    decimalSeparator,
    formatSelectedCells,
    functionLanguage,
    locale,
    rememberCustomColor,
    thousandsSeparator,
  };
}
