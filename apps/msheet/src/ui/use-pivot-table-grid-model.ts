import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandResult,
  SpreadsheetPivotTableGridFilterMenuReadModel,
  SpreadsheetPivotTableGridFilterMenuTarget,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export interface PivotTableGridActions {
  closeFilterMenu(): void;
  dispatchFieldCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
  openFilterMenu(target: SpreadsheetPivotTableGridFilterMenuTarget): boolean;
  selectHeader(coord: { row: number; col: number }): void;
}

export interface PivotTableGridModel {
  actions: PivotTableGridActions;
  filterMenu: SpreadsheetPivotTableGridFilterMenuReadModel | null;
}

export function usePivotTableGridModel(): PivotTableGridModel {
  const filterMenu = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSpreadsheetSessionRuntimeBinding()
      .session.pivotTables.getActiveGridFilterMenuReadModel(),
  );
  const closeFilterMenu = useCallback(() => {
    getSpreadsheetSessionRuntimeBinding()
      .interaction.handlePivotTableFilterMenuIntent({
        kind: "closePivotTableFilterMenu",
      });
  }, []);
  const dispatchFieldCommand = useCallback(
    (command: SpreadsheetPivotTableFieldCommand) =>
      getSpreadsheetSessionRuntimeBinding()
        .session.pivotTables.dispatchFieldCommand(command),
    [],
  );
  const openFilterMenu = useCallback(
    (target: SpreadsheetPivotTableGridFilterMenuTarget) =>
      getSpreadsheetSessionRuntimeBinding()
        .interaction.handlePivotTableFilterMenuIntent({
          kind: "openPivotTableFilterMenu",
          target,
        }),
    [],
  );
  const selectHeader = useCallback((coord: {
    row: number;
    col: number;
  }) => {
    const { interaction } = getSpreadsheetSessionRuntimeBinding();
    interaction.pointerDownOnCell(coord);
    interaction.pointerUp();
    interaction.focusGrid();
  }, []);
  const actions = useMemo<PivotTableGridActions>(() => ({
    closeFilterMenu,
    dispatchFieldCommand,
    openFilterMenu,
    selectHeader,
  }), [
    closeFilterMenu,
    dispatchFieldCommand,
    openFilterMenu,
    selectHeader,
  ]);

  return { actions, filterMenu };
}
