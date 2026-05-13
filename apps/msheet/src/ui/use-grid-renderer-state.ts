import { useMemo } from "react";
import { useShallow } from "zustand/react/shallow";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridRendererDerivedInput } from "./use-grid-renderer-derived-input";
import { selectGridRendererStoreInput } from "./grid-renderer-store-input-selector";
import {
  selectGridRendererState,
  type GridRendererState,
} from "./grid-renderer-state-selector";
import type {
  GridRendererCellReader,
} from "./grid-renderer-cell-source";

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export function useGridRendererState(): GridRendererState {
  const storeInput = useSpreadsheetStore(
    useShallow(selectGridRendererStoreInput),
  );
  const derivedInput = useGridRendererDerivedInput();

  return useMemo(
    () => selectGridRendererState({
      ...storeInput,
      ...derivedInput,
    }, {
      reader: GRID_RENDERER_CELL_READER,
    }),
    [
      derivedInput,
      storeInput,
    ],
  );
}
