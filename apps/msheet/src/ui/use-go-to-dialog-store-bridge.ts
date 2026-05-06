import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useGoToDialogStoreBridge() {
  const recentTargets = useSpreadsheetStore((state) => state.recentGoToTargets);
  const namedRanges = useSpreadsheetStore((state) => state.namedRanges);

  const namedRangeNames = useMemo(
    () => Object.values(namedRanges)
      .map((namedRange) => namedRange.name)
      .sort((left, right) => left.localeCompare(right)),
    [namedRanges],
  );

  return {
    goTo: useSpreadsheetStore((state) => state.goTo),
    goToSpecial: useSpreadsheetStore((state) => state.goToSpecial),
    namedRangeNames,
    recentTargets,
  };
}
