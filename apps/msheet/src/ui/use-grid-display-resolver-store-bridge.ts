import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createCellDisplayResolver,
  type CellDisplayResolver,
} from "./spreadsheet-ui-session";

export interface GridDisplayResolverStoreBridge {
  resolveMeasuredDisplay: CellDisplayResolver;
}

interface UseGridDisplayResolverStoreBridgeArgs {
  activeSheetCellsKey: string;
  activeSheetId: string;
}

export function useGridDisplayResolverStoreBridge({
  activeSheetCellsKey,
  activeSheetId,
}: UseGridDisplayResolverStoreBridgeArgs): GridDisplayResolverStoreBridge {
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const resolveMeasuredDisplay = useMemo(
    () => createCellDisplayResolver(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    ),
    [
      activeSheetCellsKey,
      activeSheetId,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    ],
  );

  return {
    resolveMeasuredDisplay,
  };
}
