import { useMemo } from "react";
import {
  getGoToNamedRangeNames,
  goTo,
  goToSpecial,
} from "../store/go-to-dialog-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useGoToDialogStoreBridge() {
  const recentTargets = useSpreadsheetStore((state) => state.recentGoToTargets);
  const namedRanges = useSpreadsheetStore((state) => state.namedRanges);

  const namedRangeNames = useMemo(
    () => getGoToNamedRangeNames(namedRanges),
    [namedRanges],
  );

  return {
    goTo,
    goToSpecial,
    namedRangeNames,
    recentTargets,
  };
}
