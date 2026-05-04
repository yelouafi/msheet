import { useMemo } from "react";
import { getGridAutofillPlan } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { AutofillPlan, CellCoord } from "./spreadsheet-ui-session";

export function useGridAutofillStoreBridge() {
  return useMemo(
    () => ({
      canStartAutofillDrag: (): boolean => {
        const state = useSpreadsheetStore.getState();
        return !state.editingCell && !state.isFormulaMode();
      },
      commitAutofill: (coord: CellCoord): boolean => {
        if (!getGridAutofillPlan(coord)) return false;

        useSpreadsheetStore.getState().autofillSelectionTo(coord);
        return true;
      },
      getAutofillPlan: (coord: CellCoord): AutofillPlan | null => (
        getGridAutofillPlan(coord)
      ),
    }),
    [],
  );
}
