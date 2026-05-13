import { useMemo } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameModels,
  GridRendererInput,
  GridRendererSnapshot,
} from "./spreadsheet-ui-renderer";

interface UseGridFrameModelsFromInputOptions {
  input: GridRendererInput<CellReadModel, CellReadContext>;
}

interface UseGridFrameModelsFromSnapshotOptions {
  snapshot: GridRendererSnapshot<CellReadModel, CellReadContext>;
}

export function useGridFrameModelsFromInput({
  input,
}: UseGridFrameModelsFromInputOptions): GridFrameModels {
  return useMemo(
    () => gridRenderController.createFrameModelsFromRendererInput(input),
    [
      input,
    ],
  );
}

export function useGridFrameModelsFromSnapshot({
  snapshot,
}: UseGridFrameModelsFromSnapshotOptions): GridFrameModels {
  return useGridFrameModelsFromInput({ input: snapshot });
}
